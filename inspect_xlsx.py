import json
import re
import sys
import zipfile
import xml.etree.ElementTree as ET


NS = {
    "main": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "rel": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
    "pkgrel": "http://schemas.openxmlformats.org/package/2006/relationships",
}


def col_index(cell_ref: str) -> int:
    letters = re.match(r"[A-Z]+", cell_ref).group(0)
    index = 0
    for letter in letters:
        index = index * 26 + (ord(letter) - ord("A") + 1)
    return index - 1


def read_shared_strings(zf: zipfile.ZipFile) -> list[str]:
    try:
        root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
    except KeyError:
        return []
    values = []
    for item in root.findall("main:si", NS):
        text = "".join(t.text or "" for t in item.findall(".//main:t", NS))
        values.append(text)
    return values


def workbook_sheets(zf: zipfile.ZipFile) -> list[tuple[str, str]]:
    workbook = ET.fromstring(zf.read("xl/workbook.xml"))
    rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
    rel_targets = {
        rel.attrib["Id"]: rel.attrib["Target"]
        for rel in rels.findall("pkgrel:Relationship", NS)
    }
    sheets = []
    for sheet in workbook.findall(".//main:sheet", NS):
        rid = sheet.attrib[f"{{{NS['rel']}}}id"]
        target = rel_targets[rid].lstrip("/")
        if not target.startswith("xl/"):
            target = "xl/" + target
        sheets.append((sheet.attrib["name"], target))
    return sheets


def cell_value(cell: ET.Element, shared_strings: list[str]):
    value = cell.find("main:v", NS)
    if value is None:
        inline = cell.find(".//main:t", NS)
        return inline.text if inline is not None else ""
    raw = value.text or ""
    if cell.attrib.get("t") == "s":
        return shared_strings[int(raw)]
    return raw


def read_rows(zf: zipfile.ZipFile, sheet_path: str, shared_strings: list[str], max_rows=5):
    root = ET.fromstring(zf.read(sheet_path))
    rows = []
    for row in root.findall(".//main:sheetData/main:row", NS)[:max_rows]:
        values = []
        for cell in row.findall("main:c", NS):
            idx = col_index(cell.attrib["r"])
            while len(values) <= idx:
                values.append("")
            values[idx] = cell_value(cell, shared_strings)
        rows.append(values)
    return rows


def main():
    path = sys.argv[1]
    with zipfile.ZipFile(path) as zf:
        shared = read_shared_strings(zf)
        result = []
        for name, sheet_path in workbook_sheets(zf):
            rows = read_rows(zf, sheet_path, shared, max_rows=6)
            result.append({"sheet": name, "path": sheet_path, "rows": rows})
        print(json.dumps(result, ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
