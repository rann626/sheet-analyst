#!/usr/bin/env python3
"""Generate examples/sales.xlsx using only the Python standard library.

The generated workbook is a valid OOXML .xlsx file with shared strings,
numeric cells, and Excel date serials. It exists so the XLSX reader in
analyze_sheet.py can be tested without installing openpyxl or pandas.
"""

from __future__ import annotations

import csv
import datetime as dt
from pathlib import Path
from xml.sax.saxutils import escape
import zipfile

ROOT = Path(__file__).resolve().parent.parent
CSV_PATH = ROOT / "examples" / "sales.csv"
XLSX_PATH = ROOT / "examples" / "sales.xlsx"
EPOCH = dt.date(1899, 12, 30)  # Excel 1900 date system with the leap-year bug offset


def parse_date(value: str) -> int | None:
    text = value.strip()
    for fmt in ("%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%d %H:%M:%S"):
        try:
            return (dt.datetime.strptime(text, fmt).date() - EPOCH).days
        except ValueError:
            continue
    return None


def parse_number(value: str) -> float | int | None:
    text = value.strip().replace(",", "").replace("$", "")
    if not text:
        return None
    try:
        num = float(text)
    except ValueError:
        return None
    return int(num) if num.is_integer() else num


def col_letter(index: int) -> str:
    name = ""
    while index > 0:
        index, rem = divmod(index - 1, 26)
        name = chr(65 + rem) + name
    return name


def main() -> None:
    with CSV_PATH.open("r", encoding="utf-8-sig", newline="") as fh:
        raw_rows = list(csv.reader(fh))
    headers = [h.strip() for h in raw_rows[0]]
    rows = [r for r in raw_rows[1:] if any(c.strip() for c in r)]

    shared: list[str] = []
    shared_index: dict[str, int] = {}

    def sid(text: str) -> int:
        if text not in shared_index:
            shared_index[text] = len(shared)
            shared.append(text)
        return shared_index[text]

    sheet_rows: list[str] = []
    for row_idx, row in enumerate([headers] + rows, start=1):
        cells: list[str] = []
        for col_idx, value in enumerate(row, start=1):
            text = value.strip()
            if not text or text.upper() in {"N/A", "NULL", "-"}:
                continue
            ref = f"{col_letter(col_idx)}{row_idx}"
            if row_idx == 1:
                cells.append(f'<c r="{ref}" t="s"><v>{sid(text)}</v></c>')
                continue
            header = headers[col_idx - 1]
            if header == "date" and (serial := parse_date(text)) is not None:
                cells.append(f'<c r="{ref}" s="1"><v>{serial}</v></c>')
            elif header in {"units", "unit_price", "amount"} and (
                num := parse_number(text)
            ) is not None:
                cells.append(f'<c r="{ref}"><v>{num}</v></c>')
            else:
                cells.append(f'<c r="{ref}" t="inlineStr"><is><t xml:space="preserve">{escape(text)}</t></is></c>')
        sheet_rows.append(f'<row r="{row_idx}">{"".join(cells)}</row>')

    content_types = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Default Extension="xml" ContentType="application/xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>
</Types>"""

    root_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>
</Relationships>"""

    workbook = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
  <sheets><sheet name="Sales" sheetId="1" r:id="rId1"/></sheets>
</workbook>"""

    workbook_rels = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
  <Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
</Relationships>"""

    styles = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="1"><fill><patternFill patternType="none"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="14" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
</styleSheet>"""

    shared_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        f'count="{len(shared)}" uniqueCount="{len(shared)}">'
        + "".join(f"<si><t>{escape(s)}</t></si>" for s in shared)
        + "</sst>"
    )

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<dimension ref="A1:{col_letter(len(headers))}{len(rows) + 1}"/>'
        "<sheetData>" + "".join(sheet_rows) + "</sheetData></worksheet>"
    )

    with zipfile.ZipFile(XLSX_PATH, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("[Content_Types].xml", content_types)
        zf.writestr("_rels/.rels", root_rels)
        zf.writestr("xl/workbook.xml", workbook)
        zf.writestr("xl/_rels/workbook.xml.rels", workbook_rels)
        zf.writestr("xl/styles.xml", styles)
        zf.writestr("xl/sharedStrings.xml", shared_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)

    print(f"Generated {XLSX_PATH} ({XLSX_PATH.stat().st_size} bytes, {len(rows)} data rows)")


if __name__ == "__main__":
    main()
