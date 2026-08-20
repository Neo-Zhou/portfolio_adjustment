from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import zipfile
from pathlib import Path
from xml.etree import ElementTree as ET


NS = {"m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main"}
REL_NS = {"r": "http://schemas.openxmlformats.org/package/2006/relationships"}


def excel_date(value: float) -> str:
    base = dt.datetime(1899, 12, 30)
    return (base + dt.timedelta(days=value)).isoformat(sep=" ")


def column_index(ref: str) -> int:
    letters = re.match(r"[A-Z]+", ref).group(0)
    out = 0
    for ch in letters:
        out = out * 26 + ord(ch) - 64
    return out - 1


def read_workbook(path: Path) -> dict[str, list[list[object]]]:
    with zipfile.ZipFile(path) as zf:
        shared = []
        if "xl/sharedStrings.xml" in zf.namelist():
            root = ET.fromstring(zf.read("xl/sharedStrings.xml"))
            for si in root.findall("m:si", NS):
                shared.append("".join(t.text or "" for t in si.iterfind(".//m:t", NS)))

        date_styles = set()
        if "xl/styles.xml" in zf.namelist():
            styles = ET.fromstring(zf.read("xl/styles.xml"))
            custom_date_ids = set()
            for fmt in styles.findall("m:numFmts/m:numFmt", NS):
                code = (fmt.attrib.get("formatCode") or "").lower()
                if re.search(r"[ymdhis]", re.sub(r'"[^"]*"|\\.', "", code)):
                    custom_date_ids.add(int(fmt.attrib["numFmtId"]))
            built_in_date_ids = set(range(14, 23)) | set(range(27, 37)) | set(range(45, 48)) | set(range(50, 59))
            for idx, xf in enumerate(styles.findall("m:cellXfs/m:xf", NS)):
                num_fmt_id = int(xf.attrib.get("numFmtId", 0))
                if num_fmt_id in built_in_date_ids or num_fmt_id in custom_date_ids:
                    date_styles.add(idx)

        workbook = ET.fromstring(zf.read("xl/workbook.xml"))
        rels = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        targets = {r.attrib["Id"]: r.attrib["Target"] for r in rels.findall("r:Relationship", REL_NS)}
        result = {}
        for sheet in workbook.findall("m:sheets/m:sheet", NS):
            name = sheet.attrib["name"]
            rid = sheet.attrib["{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"]
            target = targets[rid].replace("\\", "/")
            sheet_path = target.lstrip("/") if target.startswith("/") else "xl/" + target.lstrip("/")
            root = ET.fromstring(zf.read(sheet_path))
            rows = []
            for row in root.findall("m:sheetData/m:row", NS):
                cells = {}
                for cell in row.findall("m:c", NS):
                    ref = cell.attrib["r"]
                    idx = column_index(ref)
                    cell_type = cell.attrib.get("t")
                    style_idx = int(cell.attrib.get("s", 0))
                    v = cell.find("m:v", NS)
                    inline = cell.find("m:is", NS)
                    if inline is not None:
                        value = "".join(t.text or "" for t in inline.iterfind(".//m:t", NS))
                    elif v is None:
                        value = None
                    elif cell_type == "s":
                        value = shared[int(v.text)]
                    elif cell_type == "b":
                        value = v.text == "1"
                    elif cell_type in {"str", "e"}:
                        value = v.text
                    else:
                        number = float(v.text)
                        if style_idx in date_styles:
                            value = excel_date(number)
                        else:
                            value = int(number) if number.is_integer() else number
                    cells[idx] = value
                if cells:
                    width = max(cells) + 1
                    rows.append([cells.get(i) for i in range(width)])
            result[name] = rows
        return result


def main() -> None:
    parser = argparse.ArgumentParser()
    parser.add_argument("path", type=Path)
    args = parser.parse_args()
    print(json.dumps(read_workbook(args.path), ensure_ascii=False, indent=2))


if __name__ == "__main__":
    main()
