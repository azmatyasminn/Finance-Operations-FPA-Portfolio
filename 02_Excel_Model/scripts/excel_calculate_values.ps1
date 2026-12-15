# Step 2 of the build: let Microsoft Excel calculate every formula, then export the results.
#
# Opens the workbook READ-ONLY in Excel (works even when Office is not activated and cannot save),
# runs a full recalculation, and writes one line per formula cell to a tab-separated file:
#     Sheet <TAB> Row <TAB> Column <TAB> Type(num|str|bool|err|empty) <TAB> Value
# store_excel_values.py then stores these Excel-calculated values inside the .xlsx.
#
# Usage (PowerShell):
#   .\excel_calculate_values.ps1 -Path "C:\...\Finance_FPA_Model_FY2025-26.xlsx" -Out "C:\...\excel_values.tsv"
param([Parameter(Mandatory = $true)][string]$Path,
      [Parameter(Mandatory = $true)][string]$Out)
$ErrorActionPreference = 'Stop'
$inv = [Globalization.CultureInfo]::InvariantCulture
$xl = New-Object -ComObject Excel.Application
try {
    $xl.DisplayAlerts = $false
    $wb = $xl.Workbooks.Open($Path, 0, $true)          # read-only: the workbook file is never modified
    $xl.CalculateFull()
    $lines = New-Object System.Collections.Generic.List[string]
    $errors = 0
    foreach ($ws in $wb.Worksheets) {
        $ur = $ws.UsedRange; $r0 = $ur.Row; $c0 = $ur.Column
        $f = $ur.Formula; $v = $ur.Value2                 # bulk read: fast
        $nr = $ur.Rows.Count; $nc = $ur.Columns.Count
        for ($i = 1; $i -le $nr; $i++) {
            for ($j = 1; $j -le $nc; $j++) {
                if ($nr -eq 1 -and $nc -eq 1) { $ff = $f; $vv = $v } else { $ff = $f[$i, $j]; $vv = $v[$i, $j] }
                if ($ff -is [string] -and $ff.StartsWith('=')) {
                    if ($vv -eq $null) { $t = 'empty'; $s = '' }
                    elseif ($vv -is [int]) { $t = 'err'; $s = [string]$vv; $errors++ }
                    elseif ($vv -is [double]) { $t = 'num'; $s = $vv.ToString('R', $inv) }
                    elseif ($vv -is [bool]) { $t = 'bool'; $s = [string][int]$vv }
                    else { $t = 'str'; $s = ([string]$vv) -replace "[`t`r`n]", ' ' }
                    $lines.Add($ws.Name + "`t" + ($r0 + $i - 1) + "`t" + ($c0 + $j - 1) + "`t" + $t + "`t" + $s)
                }
            }
        }
    }
    [IO.File]::WriteAllLines($Out, $lines)
    "Excel version: " + $xl.Version
    "Formula cells calculated: " + $lines.Count
    "Formula cells with an Excel error: " + $errors
    $wb.Close($false)
} finally {
    try { $xl.Quit() } catch { }
    [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
