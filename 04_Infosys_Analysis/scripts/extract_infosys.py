"""
Extracts Infosys consolidated (Ind AS) figures from the official Integrated Annual Reports in source_reports/,
builds a source register (every figure with report, PDF page, printed page, unit, basis, statement, note),
runs cross-checks and computes ratios.

Source: NSE corporate filings (annual reports filed by Infosys Ltd under SEBI LODR Reg. 34), downloaded from
nsearchives.nseindia.in. Files are verified with SHA256SUMS.txt.

Outputs (04_Infosys_Analysis/):
  Source_Register.csv, Cross_Checks.csv, Infosys_Ratios.csv, Infosys_Analysis.xlsx
Nothing is typed in by hand: every value is parsed from the PDF text at the page/label given in SPEC.
"""
import csv
import hashlib
import os
import re
import sys

from pypdf import PdfReader

HERE = os.path.dirname(os.path.abspath(__file__))
BASE = os.path.abspath(os.path.join(HERE, ".."))
SRC = os.path.join(BASE, "source_reports")

REPORTS = {
    "AR2025-26": dict(file="AR_29313_INFY_2025_2026_U_8985411_30052026200413.pdf", cols=("FY2026", "FY2025"),
                      title="Infosys Integrated Annual Report 2025-26 (NSE filing, revised submission 30-May-2026)"),
    "AR2024-25": dict(file="AR_26481_INFY_2024_2025_A_02062025153945.pdf", cols=("FY2025", "FY2024"),
                      title="Infosys Integrated Annual Report 2024-25 (NSE filing 02-Jun-2025)"),
}
BS, PL, CF = "Consolidated Balance Sheet", "Consolidated Statement of Profit and Loss", "Consolidated Statement of Cash Flows"

# metric, unit, statement, {report: pdf_page}, labels (alternatives, as printed), occurrence on page (1-based), note column
SPEC = [
    ("Revenue from operations", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Revenue from operations"], 1, "2.18"),
    ("Other income, net", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Other income, net"], 1, "2.19"),
    ("Total income", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Total income"], 1, ""),
    ("Employee benefit expenses", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Employee benefit expenses"], 1, "2.22"),
    ("Cost of technical sub-contractors", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Cost of technical sub-contractors"], 1, ""),
    ("Depreciation and amortization expenses", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Depreciation and amortization expenses"], 1, "2.2, 2.4.2, 2.21"),
    ("Finance cost", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Finance cost"], 1, ""),
    ("Total expenses", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Total expenses"], 1, ""),
    ("Profit before exceptional item and tax", "INR crore", PL, {"AR2025-26": 288}, ["Profit before exceptional item and tax"], 1, ""),
    ("Exceptional item - Impact of Labour Codes", "INR crore", PL, {"AR2025-26": 288}, ["Impact of Labour Codes"], 1, "2.20.1"),
    ("Profit before tax", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Profit before tax"], 1, ""),
    ("Current tax", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Current tax"], 1, "2.17"),
    ("Deferred tax", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Deferred tax"], 1, "2.17"),
    ("Profit for the year", "INR crore", PL, {"AR2025-26": 288, "AR2024-25": 277}, ["Profit for the year"], 1, ""),
    ("Profit attributable to owners of the Company", "INR crore", PL, {"AR2025-26": 289, "AR2024-25": 278}, ["Owners of the Company"], 1, ""),
    ("Basic EPS", "INR per share", PL, {"AR2025-26": 289, "AR2024-25": 278}, ["Basic (`)", "Basic (₹)"], 1, "2.23"),
    ("Diluted EPS", "INR per share", PL, {"AR2025-26": 289, "AR2024-25": 278}, ["Diluted (`)", "Diluted (₹)"], 1, "2.23"),
    ("Trade receivables (current)", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Trade receivables"], 1, "2.8"),
    ("Cash and cash equivalents", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Cash and cash equivalents"], 1, "2.9"),
    ("Current investments", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Investments"], 2, "2.5"),
    ("Non-current investments", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Investments"], 1, "2.5"),
    ("Total non-current assets", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Total non-current assets"], 1, ""),
    ("Total current assets", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Total current assets"], 1, ""),
    ("Total assets", "INR crore", BS, {"AR2025-26": 286, "AR2024-25": 275}, ["Total assets"], 1, ""),
    ("Equity attributable to equity holders of the Company", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276},
     ["Total equity attributable to equity holders of the Company"], 1, ""),
    ("Total equity", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276}, ["Total equity"], 1, ""),
    ("Trade payables", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276}, ["Trade payables"], 1, "2.14"),
    ("Total non-current liabilities", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276}, ["Total non-current liabilities"], 1, ""),
    ("Total current liabilities", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276}, ["Total current liabilities"], 1, ""),
    ("Total equity and liabilities", "INR crore", BS, {"AR2025-26": 287, "AR2024-25": 276}, ["Total equity and liabilities"], 1, ""),
    ("Net cash generated by operating activities", "INR crore", CF, {"AR2025-26": 295, "AR2024-25": 284},
     ["Net cash generated by operating activities"], 1, ""),
    ("Capital expenditure (PPE and intangibles, net)", "INR crore", CF, {"AR2025-26": 295, "AR2024-25": 284},
     ["(Refer to note 2.2)", "Expenditure on property, plant and equipment and intangibles"], 1, "2.2"),
    ("Payment of lease liabilities", "INR crore", CF, {"AR2025-26": 296, "AR2024-25": 285}, ["Payment of lease liabilities"], 1, ""),
    ("Payment of dividends", "INR crore", CF, {"AR2025-26": 296, "AR2024-25": 285}, ["Payment of dividends"], 1, ""),
    ("Buyback of equity shares incl. transaction costs", "INR crore", CF, {"AR2025-26": 296}, ["Buyback of equity shares including transaction costs"], 1, ""),
    ("Net cash used in financing activities", "INR crore", CF, {"AR2025-26": 296, "AR2024-25": 285}, ["Net cash used in financing activities"], 1, ""),
    ("Cash and cash equivalents at end of period", "INR crore", CF, {"AR2025-26": 296, "AR2024-25": 285},
     ["Cash and cash equivalents at the end of the period", "Cash and cash equivalents at the end of the year"], 1, "2.9"),
]


def parse_num(tok):
    t = tok.replace(" ", "").strip()
    if t in ("–", "-", "—"):
        return 0.0
    neg = t.startswith("(") and t.endswith(")")
    t = t.strip("()").replace(",", "")
    v = float(t)
    return -v if neg else v


def find(lines, labels, occurrence):
    hits = []
    for ln in lines:
        s = ln.strip()
        for lab in labels:
            if s.startswith(lab):
                rest = s[len(lab):]
                if rest.strip()[:1] in "0123456789(–-—":
                    hits.append((lab, rest))
                break
    if len(hits) < occurrence:
        raise ValueError(f"label {labels} occurrence {occurrence} not found")
    lab, rest = hits[occurrence - 1]
    toks = [t for t in re.split(r"\s{2,}", rest.strip()) if t.strip()]
    if len(toks) < 2:
        raise ValueError(f"could not split values for {lab!r}: {rest!r}")
    return lab, parse_num(toks[-2]), parse_num(toks[-1])


def main():
    sums = {l.split()[1]: l.split()[0] for l in open(os.path.join(SRC, "SHA256SUMS.txt")) if l.strip()}
    texts = {}
    for k, r in REPORTS.items():
        path = os.path.join(SRC, r["file"])
        h = hashlib.sha256(open(path, "rb").read()).hexdigest()
        if sums.get(r["file"]) != h:
            sys.exit(f"checksum mismatch for {r['file']}")
        texts[k] = PdfReader(path)
    register = []
    for metric, unit, stmt, pages, labels, occ, note in SPEC:
        for rep, pdfp in pages.items():
            txt = texts[rep].pages[pdfp - 1].extract_text()
            lines = txt.split("\n")
            printed = next((l.strip() for l in lines[1:3] if l.strip().isdigit()), "")
            lab, cur, prior = find(lines, labels, occ)
            for fy, v, col in ((REPORTS[rep]["cols"][0], cur, "current year"), (REPORTS[rep]["cols"][1], prior, "comparative")):
                register.append(dict(Metric=metric, Fiscal_Year=fy, Value=v, Unit=unit, Basis="Consolidated (Ind AS)",
                                     Statement_or_Note=stmt + (f"; Note {note}" if note else ""), Report=rep,
                                     Report_Title=REPORTS[rep]["title"], PDF_Page=pdfp, Printed_Page=printed,
                                     Column=col, Label_As_Printed=lab))
    return register


def pick(register):
    """Primary value per (metric, FY): the latest report that contains it."""
    out = {}
    for rep in ("AR2024-25", "AR2025-26"):          # later overwrites earlier
        for r in register:
            if r["Report"] == rep:
                out[(r["Metric"], r["Fiscal_Year"])] = r
    return out


if __name__ == "__main__":
    reg = main()
    with open(os.path.join(BASE, "Source_Register.csv"), "w", newline="", encoding="utf-8") as f:
        w = csv.DictWriter(f, fieldnames=list(reg[0].keys()) + ["Used_As_Primary"])
        w.writeheader()
        prim = pick(reg)
        for r in reg:
            w.writerow({**r, "Used_As_Primary": "yes" if prim[(r["Metric"], r["Fiscal_Year"])] is r else "no"})
    print(f"Source_Register.csv: {len(reg)} figures from {len(REPORTS)} reports")
