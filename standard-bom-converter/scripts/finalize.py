"""Restore the standard BOM Excel filter and workbook settings after export."""
import os
import sys
from io import BytesIO
from pathlib import Path
from zipfile import ZipFile, ZIP_DEFLATED
import xml.etree.ElementTree as ET

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
ET.register_namespace("", NS)
ET.register_namespace("r", "http://schemas.openxmlformats.org/officeDocument/2006/relationships")


def tag(name):
    return f"{{{NS}}}{name}"


def update_sheet(root):
    data = root.find(tag("sheetData"))
    last_row = 7
    for row in list(data):
        index = int(row.get("r"))
        if index > 7 and row.find(f"{tag('c')}[@r='A{index}']/{tag('v')}") is None:
            data.remove(row)
        else:
            last_row = max(last_row, index)
    for name in ("dimension", "autoFilter", "pageSetup"):
        node = root.find(tag(name))
        if node is not None:
            root.remove(node)
    root.insert(0, ET.Element(tag("dimension"), {"ref": f"A1:R{last_row}"}))
    root.insert(list(root).index(data) + 1, ET.Element(tag("autoFilter"), {"ref": f"A7:R{last_row}"}))
    margins = root.find(tag("pageMargins"))
    if margins is not None:
        root.insert(list(root).index(margins) + 1, ET.Element(tag("pageSetup"), {"paperSize": "9", "orientation": "portrait"}))
    columns = root.find(tag("cols"))
    if columns is not None:
        columns[:] = sorted(columns, key=lambda col: int(col.get("min")))


def update_workbook(root):
    old = root.find(tag("calcPr"))
    if old is not None:
        root.remove(old)
    ET.SubElement(root, tag("calcPr"), {
        "calcMode": "autoNoTable", "iterate": "1", "iterateCount": "100", "iterateDelta": "0.001",
    })


def finalize(path):
    buffer = BytesIO()
    edits = {"xl/workbook.xml": update_workbook, "xl/worksheets/sheet1.xml": update_sheet}
    with ZipFile(path) as original, ZipFile(buffer, "w", ZIP_DEFLATED) as output:
        if not edits.keys() <= set(original.namelist()):
            raise ValueError("Expected an exported standard BOM workbook")
        for entry in original.infolist():
            content = original.read(entry)
            if entry.filename in edits:
                root = ET.fromstring(content)
                edits[entry.filename](root)
                content = ET.tostring(root, encoding="utf-8", xml_declaration=True)
            output.writestr(entry, content)
    temporary = path.with_suffix(".tmp.xlsx")
    with temporary.open("xb") as file:
        file.write(buffer.getvalue())
    os.replace(temporary, path)


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("Usage: python finalize.py <standard BOM.xlsx>")
    finalize(Path(sys.argv[1]))

