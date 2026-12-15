"""
Step 3 of the build: store the values that Microsoft Excel calculated inside the .xlsx.

openpyxl writes formulas without results. This script takes the export produced by
excel_calculate_values.ps1 and writes each Excel-calculated result into the matching formula
cell as its cached value (<v>), leaving every formula unchanged. The workbook keeps
fullCalcOnLoad, so a licensed Excel still recalculates everything when it opens the file.

Usage: python3 store_excel_values.py <workbook.xlsx> <excel_values.tsv>
"""

import os
import re
import sys
import zipfile
import xml.etree.ElementTree as ET

from openpyxl.utils import get_column_letter

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
ET.register_namespace("", NS)
ET.register_namespace("r", RNS)
ERR = {-2146826281: "#DIV/0!", -2146826246: "#N/A", -2146826259: "#NAME?", -2146826288: "#NULL!",
       -2146826252: "#NUM!", -2146826265: "#REF!", -2146826273: "#VALUE!"}


def main(xlsx, tsv):
    values = {}
    with open(tsv, encoding="utf-8-sig") as f:
        for line in f:
            sheet, r, c, t, v = line.rstrip("\r\n").split("\t", 4)
            values[(sheet, f"{get_column_letter(int(c))}{r}")] = (t, v)

    with zipfile.ZipFile(xlsx) as z:
        files = {n: z.read(n) for n in z.namelist()}
        order = z.namelist()

    wbx = ET.fromstring(files["xl/workbook.xml"])
    rels = ET.fromstring(files["xl/_rels/workbook.xml.rels"])
    target = {r.get("Id"): r.get("Target") for r in rels.findall(f"{{{PNS}}}Relationship")}
    sheet_file = {}
    for s in wbx.find(f"{{{NS}}}sheets"):
        t = target[s.get(f"{{{RNS}}}id")].lstrip("/")
        sheet_file[s.get("name")] = t if t.startswith("xl/") else "xl/" + t

    written = 0
    formula_cells = 0
    for sheet, path in sheet_file.items():
        root = ET.fromstring(files[path])
        for cell in root.iter(f"{{{NS}}}c"):
            fnode = cell.find(f"{{{NS}}}f")
            if fnode is None:
                continue
            formula_cells += 1
            key = (sheet, cell.get("r"))
            if key not in values:
                continue
            t, v = values[key]
            old = cell.find(f"{{{NS}}}v")
            if old is not None:
                cell.remove(old)
            cell.attrib.pop("t", None)
            if t == "empty":
                written += 1
                continue
            vnode = ET.SubElement(cell, f"{{{NS}}}v")
            if t == "num":
                vnode.text = v
            elif t == "bool":
                cell.set("t", "b")
                vnode.text = v
            elif t == "err":
                cell.set("t", "e")
                vnode.text = ERR.get(int(v), "#VALUE!")
            else:
                cell.set("t", "str")
                vnode.text = v
            written += 1
        files[path] = ET.tostring(root, xml_declaration=True, encoding="UTF-8")

    tmp = xlsx + ".tmp"
    with zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as z:
        for n in order:
            z.writestr(n, files[n])
    os.replace(tmp, xlsx)
    print(f"Formula cells in workbook: {formula_cells}; Excel values stored: {written}; exported by Excel: {len(values)}")
    if written != formula_cells or written != len(values):
        sys.exit("Mismatch between workbook formulas and Excel export — rebuild and re-export.")


if __name__ == "__main__":
    if len(sys.argv) != 3:
        sys.exit(__doc__)
    main(sys.argv[1], sys.argv[2])
