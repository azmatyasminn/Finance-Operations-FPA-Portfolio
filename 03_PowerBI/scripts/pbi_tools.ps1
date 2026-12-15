# Helper for automating and validating a Power BI Desktop instance that THIS script started.
# It never touches other Power BI windows the user has open.
#
#   -Action open       -Path <file.pbip>           : start Power BI Desktop with the project, print its PID
#   -Action port       -ProcId <pid>               : print the local Analysis Services port of that instance
#   -Action query      -ProcId <pid> -Dax <query>  : run a DAX query, print rows as tab-separated text
#   -Action queryfile  -ProcId <pid> -File <path>  : run each DAX query in a file (blocks separated by a line '---')
#   -Action execute    -ProcId <pid> -File <path>  : run a TMSL/XMLA command from a file ({{DATABASE}} is replaced)
#   -Action refresh    -ProcId <pid>               : full data refresh of the model (reloads the CSVs)
#   -Action dialogs    -ProcId <pid>               : list the instance's windows and their texts (errors, prompts)
#   -Action screenshot -ProcId <pid> -Out <png>    : capture the instance's main window to a PNG
#   -Action uia        -ProcId <pid>               : read dialog texts via UI Automation
#   -Action click      -ProcId <pid> -Dax <name>    : press a button / select a page tab by its name
#   -Action close      -ProcId <pid>               : stop the instance (and its engine)
param(
    [Parameter(Mandatory = $true)][string]$Action,
    [string]$Path, [int]$ProcId, [string]$Dax, [string]$File, [string]$Out, [string]$Catalog
)
$ErrorActionPreference = 'Stop'
$bin = 'C:\Program Files\Microsoft Power BI Desktop\bin'

function Get-EnginePort([int]$ParentId) {
    $eng = Get-CimInstance Win32_Process -Filter "Name='msmdsrv.exe'" | Where-Object { $_.ParentProcessId -eq $ParentId }
    if (-not $eng) { return $null }
    $m = [regex]::Match($eng.CommandLine, '-s\s+"([^"]+)"')
    if (-not $m.Success) { return $null }
    $pf = Join-Path $m.Groups[1].Value 'msmdsrv.port.txt'
    if (-not (Test-Path $pf)) { return $null }
    return ((Get-Content $pf -Encoding Unicode) -join '').Trim()
}

function Open-Conn([int]$ParentId) {
    [void][Reflection.Assembly]::LoadFrom((Join-Path $bin 'Microsoft.PowerBI.AdomdClient.dll'))
    $port = Get-EnginePort $ParentId
    if (-not $port) { throw "No Analysis Services engine found for PID $ParentId (model not loaded yet?)" }
    $cs = "Data Source=localhost:$port"; if ($Catalog) { $cs += ";Catalog=$Catalog" }
    $c = New-Object Microsoft.AnalysisServices.AdomdClient.AdomdConnection($cs)
    $c.Open()
    return $c
}

function Run-Dax($conn, [string]$q) {
    $cmd = $conn.CreateCommand(); $cmd.CommandText = $q
    $r = $cmd.ExecuteReader()
    $hdr = @(); for ($i = 0; $i -lt $r.FieldCount; $i++) { $hdr += $r.GetName($i) }
    ($hdr -join "`t")
    $inv = [Globalization.CultureInfo]::InvariantCulture
    while ($r.Read()) {
        $row = @()
        for ($i = 0; $i -lt $r.FieldCount; $i++) {
            $v = $r.GetValue($i)
            if ($v -is [double] -or $v -is [decimal]) { $row += ([double]$v).ToString('R', $inv) }
            elseif ($v -is [datetime]) { $row += $v.ToString('yyyy-MM-dd') }
            else { $row += [string]$v }
        }
        ($row -join "`t")
    }
    $r.Close()
}

Add-Type @"
using System; using System.Text; using System.Runtime.InteropServices; using System.Collections.Generic;
public class PbiWin {
  public delegate bool EP(IntPtr h, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumWindows(EP f, IntPtr l);
  [DllImport("user32.dll")] public static extern bool EnumChildWindows(IntPtr p, EP f, IntPtr l);
  [DllImport("user32.dll")] public static extern int GetWindowThreadProcessId(IntPtr h, out int pid);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetWindowText(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll", CharSet=CharSet.Unicode)] public static extern int GetClassName(IntPtr h, StringBuilder s, int n);
  [DllImport("user32.dll")] public static extern bool IsWindowVisible(IntPtr h);
  [DllImport("user32.dll")] public static extern bool GetWindowRect(IntPtr h, out RECT r);
  [DllImport("user32.dll")] public static extern bool PrintWindow(IntPtr h, IntPtr hdc, uint flags);
  [DllImport("user32.dll")] public static extern bool ShowWindow(IntPtr h, int cmd);
  [StructLayout(LayoutKind.Sequential)] public struct RECT { public int L, T, R, B; }
  public static List<IntPtr> Windows(int target) {
    var o = new List<IntPtr>();
    EnumWindows((h, l) => { int p; GetWindowThreadProcessId(h, out p); if (p == target) o.Add(h); return true; }, IntPtr.Zero);
    return o;
  }
  public static string Text(IntPtr h) { var s = new StringBuilder(2048); GetWindowText(h, s, 2048); return s.ToString(); }
  public static string Cls(IntPtr h) { var s = new StringBuilder(256); GetClassName(h, s, 256); return s.ToString(); }
  public static List<string> Children(IntPtr h) {
    var o = new List<string>();
    EnumChildWindows(h, (k, m) => { var t = Text(k); if (t.Length > 0) o.Add(t); return true; }, IntPtr.Zero);
    return o;
  }
}
"@

switch ($Action) {
    'open' {
        $p = Start-Process -FilePath (Join-Path $bin 'PBIDesktop.exe') -ArgumentList ('"' + $Path + '"') -PassThru
        $p.Id
    }
    'port' { Get-EnginePort $ProcId }
    'query' { $c = Open-Conn $ProcId; try { Run-Dax $c $Dax } finally { $c.Close() } }
    'queryfile' {
        $c = Open-Conn $ProcId
        try {
            $blocks = ((Get-Content $File -Raw) -split "(?m)^---\s*$") | Where-Object { $_.Trim() }
            foreach ($b in $blocks) {
                $ls = $b.Trim() -split "`n"
                "### " + $ls[0].Trim()                       # first line of each block is its label
                $q = ($ls | Select-Object -Skip 1) -join "`n"
                try { Run-Dax $c $q } catch { "QUERY ERROR: " + $_.Exception.Message }
            }
        } finally { $c.Close() }
    }
    'execute' {
        $c = Open-Conn $ProcId
        try {
            $text = (Get-Content $File -Raw).Replace('{{DATABASE}}', $c.Database)
            $cmd = $c.CreateCommand(); $cmd.CommandText = $text; $cmd.CommandTimeout = 600
            [void]$cmd.ExecuteNonQuery(); "OK (database " + $c.Database + ")"
        } finally { $c.Close() }
    }
    'refresh' {
        $c = Open-Conn $ProcId
        try {
            $cmd = $c.CreateCommand(); $cmd.CommandTimeout = 600
            $cmd.CommandText = '{"refresh":{"type":"full","objects":[{"database":"' + $c.Database + '"}]}}'
            [void]$cmd.ExecuteNonQuery(); "Refreshed database " + $c.Database
        } finally { $c.Close() }
    }
    'dialogs' {
        foreach ($h in [PbiWin]::Windows($ProcId)) {
            $t = [PbiWin]::Text($h); $cl = [PbiWin]::Cls($h)
            if ([PbiWin]::IsWindowVisible($h) -and ($t.Length -gt 0)) {
                "WINDOW [" + $cl + "] " + $t
                [PbiWin]::Children($h) | Select-Object -First 40 | ForEach-Object { "    " + $_ }
            }
        }
    }
    'uia' {
        # Read every text element of this instance's top-level windows via UI Automation (dialog messages, buttons)
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $root = [System.Windows.Automation.AutomationElement]::RootElement
        $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $ProcId)
        $wins = $root.FindAll([System.Windows.Automation.TreeScope]::Children, $cond)
        foreach ($w in $wins) {
            "WINDOW: " + $w.Current.Name
            if ($w.Current.Name -like '*Power BI Desktop*' -and -not $Dax) { continue }   # skip the big report tree unless asked
            $all = $w.FindAll([System.Windows.Automation.TreeScope]::Descendants, [System.Windows.Automation.Condition]::TrueCondition)
            $seen = @{}
            foreach ($e in $all) {
                $n = $e.Current.Name
                if ($n -and -not $seen.ContainsKey($n) -and $n.Length -lt 3000) { $seen[$n] = 1; "  [" + $e.Current.ControlType.ProgrammaticName.Replace('ControlType.', '') + "] " + $n }
            }
        }
    }
    'click' {
        # Invoke a button (or select a tab) with the given name inside this instance's windows. Name passed in -Dax.
        Add-Type -AssemblyName UIAutomationClient, UIAutomationTypes
        $root = [System.Windows.Automation.AutomationElement]::RootElement
        $cond = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ProcessIdProperty, $ProcId)
        $done = $false
        foreach ($w in $root.FindAll([System.Windows.Automation.TreeScope]::Children, $cond)) {
            $nc = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $Dax)
            foreach ($e in $w.FindAll([System.Windows.Automation.TreeScope]::Descendants, $nc)) {
                $pat = $null
                if ($e.TryGetCurrentPattern([System.Windows.Automation.InvokePattern]::Pattern, [ref]$pat)) { $pat.Invoke(); $done = $true; break }
                if ($e.TryGetCurrentPattern([System.Windows.Automation.SelectionItemPattern]::Pattern, [ref]$pat)) { $pat.Select(); $done = $true; break }
            }
            if ($done) { break }
        }
        if ($done) { "clicked: $Dax" } else { "not found: $Dax" }
    }
    'screenshot' {
        Add-Type -AssemblyName System.Drawing
        $main = (Get-Process -Id $ProcId).MainWindowHandle
        if ($main -eq [IntPtr]::Zero) { throw "No main window yet" }
        [void][PbiWin]::ShowWindow($main, 3)   # maximise so the full page is visible
        Start-Sleep -Milliseconds 800
        $r = New-Object PbiWin+RECT; [void][PbiWin]::GetWindowRect($main, [ref]$r)
        $bmp = New-Object System.Drawing.Bitmap ($r.R - $r.L), ($r.B - $r.T)
        $g = [System.Drawing.Graphics]::FromImage($bmp); $hdc = $g.GetHdc()
        [void][PbiWin]::PrintWindow($main, $hdc, 2); $g.ReleaseHdc($hdc); $g.Dispose()
        $bmp.Save($Out, [System.Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()
        "saved " + $Out
    }
    'close' {
        Get-CimInstance Win32_Process -Filter "Name='msmdsrv.exe'" | Where-Object { $_.ParentProcessId -eq $ProcId } |
            ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }
        Stop-Process -Id $ProcId -Force -ErrorAction SilentlyContinue
        "closed $ProcId"
    }
}
