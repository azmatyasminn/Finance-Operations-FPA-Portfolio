"""Generates DAX_Measures.md and Data_Model.md from FPA_Dashboard.SemanticModel/model.bim (single source of truth)."""
import json
import os

HERE = os.path.dirname(os.path.abspath(__file__))
OUT = os.path.abspath(os.path.join(HERE, ".."))
m = json.load(open(os.path.join(OUT, "FPA_Dashboard.SemanticModel", "model.bim"), encoding="utf-8-sig"))["model"]
tables = m["tables"]


def expr(e):
    return "\n".join(e) if isinstance(e, list) else e


# ---------------------------------------------------------------- DAX measures
L = ["# DAX Measures — FPA_Dashboard", "",
     "Generated from `FPA_Dashboard.SemanticModel/model.bim` by `scripts/export_model_docs.py`. All measures live in the `_Measures` table, "
     "grouped by display folder. Business rules match the Excel model (`02_Excel_Model`); `08_Testing/PowerBI_Test_Report.md` shows that both give the same results.", ""]
meas = next(t for t in tables if t["name"] == "_Measures")["measures"]
folders = []
for x in meas:
    if x.get("displayFolder") not in folders:
        folders.append(x.get("displayFolder"))
for f in folders:
    L += [f"## {f}", ""]
    for x in [x for x in meas if x.get("displayFolder") == f]:
        L.append(f"### {x['name']}")
        if x.get("description"):
            L.append(f"_{x['description']}_  ")
        L += [f"Format: `{x.get('formatString', '')}`", "", "```dax", f"{x['name']} =", expr(x["expression"]), "```", ""]
L += ["## Calculated columns", ""]
for t in tables:
    cc = [c for c in t["columns"] if c.get("type") == "calculated"]
    for c in cc:
        L += [f"### {t['name']}[{c['name']}]", "", "```dax", expr(c["expression"]), "```", ""]
for t in tables:
    src = t["partitions"][0]["source"]
    if src["type"] == "calculated":
        L += [f"## Calculated table: {t['name']}", "", "```dax", expr(src["expression"]), "```", ""]
open(os.path.join(OUT, "DAX_Measures.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")

# ---------------------------------------------------------------- data model
L = ["# Data Model & Relationship Map — FPA_Dashboard", "",
     "Generated from `model.bim` by `scripts/export_model_docs.py`.", "",
     "## Relationship map", "",
     "All relationships are many-to-one (many side → one side), with single-direction filtering from the one side.", "",
     "```", "Customer   1 ──< Sales[CustomerID]       Sales 1 ──< Receipts[InvoiceID]",
     "Vendor     1 ──< Bills[VendorID]         Bills 1 ──< Payments[BillID]",
     "Department 1 ──< Bills | Expenses | Budget | PnL_Entries   (DepartmentID)",
     "DimDate    1 ──< Sales[InvoiceDate] | Bills[BillDate] | Expenses[Date] | Cashbook[Date]",
     "                 | Bank_Statement[Date] | Budget[Month] | PnL_Entries[Date]",
     "Stand-alone: Settings (assumptions), Opening_Balances, Rec_Exceptions, DQ_Duplicate_Invoices, _Measures", "```", "",
     "| From (many) | To (one) |", "|---|---|"]
for r in m["relationships"]:
    L.append(f"| {r['fromTable']}[{r['fromColumn']}] | {r['toTable']}[{r['toColumn']}] |")
L += ["", "**Design notes**", "",
      "- Receipts link to Sales through `InvoiceID` only (and Payments to Bills through `BillID`). They have no direct date relationship, "
      "so there are no ambiguous filter paths. Invoice ageing uses the invoice due date against `Settings[ReportDate]`.",
      "- `Sales` is de-duplicated in Power Query (`Table.Distinct` on InvoiceID), so the one-side key is unique. The removed duplicate is listed in `DQ_Duplicate_Invoices`.",
      "- `Settings` is a one-row table with the same assumptions as the Excel `Assumptions` sheet (report date, tax rate, bank date tolerance, forecast percentages).",
      "- `PnL_Entries` combines revenue (Sales), vendor bills and expenses into one table with a P&L line and group, which drives the P&L matrix and the monthly P&L chart.",
      "- `Rec_Exceptions` is a DAX calculated table of all cashbook and bank items that are not plain matches (the reconciling items).", "",
      "## Tables", "", "| Table | Source | Rows of note | Columns (calculated in *italics*) |", "|---|---|---|---|"]
for t in tables:
    src = t["partitions"][0]["source"]
    e = expr(src["expression"])
    if src["type"] == "calculated":
        s = "DAX calculated table"
    elif "File.Contents" in e:
        s = "CSV: `" + e.split('SourceFolder & "')[1].split('"')[0] + "`"
    elif "Table.Combine" in e:
        s = "Power Query: Sales + Bills + Expenses"
    else:
        s = "Power Query (generated)"
    note = {"Sales": "duplicate InvoiceID removed", "DimDate": "1-Apr-2025 to 31-Mar-2026", "Settings": "1 row",
            "_Measures": "measure container", "DQ_Duplicate_Invoices": "IDs that occur more than once"}.get(t["name"], "")
    cols = ", ".join(f"*{c['name']}*" if c.get("type") == "calculated" else c["name"] for c in t["columns"])
    L.append(f"| {t['name']}{' (hidden)' if t.get('isHidden') else ''} | {s} | {note} | {cols} |")
L += ["", "## Parameter", "", "`SourceFolder` (Power Query parameter) is the folder with the project CSVs. Its default is "
      f"`{expr(m['expressions'][0]['expression']).split(' meta')[0]}`. If the project folder is moved, change it in "
      "*Transform data → Manage parameters*, then click *Refresh*."]
open(os.path.join(OUT, "Data_Model.md"), "w", encoding="utf-8").write("\n".join(L) + "\n")
print("wrote DAX_Measures.md, Data_Model.md:", len(meas), "measures,", len(m["relationships"]), "relationships")
