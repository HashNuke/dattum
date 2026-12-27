"""Build a synthetic Strict pivot input without importing the Dattum writer.

The source of the three pivot-specific parts is our Calc-authored fixture.
The worksheet grids, workbook and package graph are specified independently.
"""

from hashlib import sha256
from pathlib import Path
from xml.etree import ElementTree
from xml.sax.saxutils import escape
from zipfile import ZipFile, ZipInfo

ROOT = Path(__file__).parent
PACKAGE = "http://schemas.openxmlformats.org/package/2006/"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."
SHEET = "http://purl.oclc.org/ooxml/spreadsheetml/main"
LINK = "http://purl.oclc.org/ooxml/officeDocument/relationships"
CALC = ROOT / "calc-pivot.xlsx"
CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
RECORDS = "xl/pivotCache/pivotCacheRecords1.xml"
REPORT = "xl/pivotTables/pivotTable1.xml"

SALES = [
    ["Region", "Product", "Units", "Unit price", "Amount"],
    ["East", "Tea", 2, 4.5, 9],
    ["East", "Coffee", 1, 6, 6],
    ["West", "Tea", 3, 4.5, 13.5],
    ["West", "Coffee", 2, 6, 12],
]
SUMMARY = [
    ["Sum - Amount", "Product"],
    ["Region", "Coffee", "Tea", "Total Result"],
    ["East", 6, 9, 15],
    ["West", 12, 13.5, 25.5],
    ["Total Result", 18, 22.5, 40.5],
]


def worksheet(rows):
    result = [f'<worksheet xmlns="{SHEET}"><sheetData>']
    for number, row in enumerate(rows, 1):
        result.append(f'<row r="{number}">')
        for col, value in zip("ABCDE", row):
            ref = f'{col}{number}'
            if isinstance(value, str):
                result.append(f'<c r="{ref}" t="inlineStr"><is><t>{escape(value)}</t></is></c>')
            else:
                result.append(f'<c r="{ref}"><v>{value}</v></c>')
        result.append('</row>')
    return "".join(result) + "</sheetData></worksheet>"


def relationships(*entries):
    items = "".join(
        f'<Relationship Id="{key}" Type="{LINK}/{kind}" Target="{path}"/>'
        for key, kind, path in entries
    )
    return f'<Relationships xmlns="{PACKAGE}relationships">{items}</Relationships>'


def build():
    if sha256(CALC.read_bytes()).hexdigest() != "8cafe207d6e734c92994e7f3e09ec674f4f418bcf32b43d99c32b86ad6c46721":
        raise ValueError("Check the original Calc fixture")
    types = {
        "xl/workbook.xml": "sheet.main",
        "xl/worksheets/sheet1.xml": "worksheet",
        "xl/worksheets/sheet2.xml": "worksheet",
        CACHE: "pivotCacheDefinition",
        RECORDS: "pivotCacheRecords",
        REPORT: "pivotTable",
    }
    overrides = "".join(
        f'<Override PartName="/{part}" ContentType="{MIME}{kind}+xml"/>'
        for part, kind in types.items()
    )
    files = {
        "[Content_Types].xml": f"""<Types xmlns="{PACKAGE}content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  {overrides}
</Types>""",
        "_rels/.rels": relationships(("root", "officeDocument", "xl/workbook.xml")),
        "xl/workbook.xml": f"""<workbook xmlns="{SHEET}" xmlns:link="{LINK}" conformance="strict">
  <sheets>
    <sheet name="Sales" sheetId="7" link:id="input"/>
    <sheet name="Summary" sheetId="11" link:id="result"/>
  </sheets>
  <pivotCaches><pivotCache cacheId="1" link:id="data"/></pivotCaches>
</workbook>""",
        "xl/_rels/workbook.xml.rels": relationships(
            ("result", "worksheet", "worksheets/sheet2.xml"),
            ("data", "pivotCacheDefinition", "pivotCache/pivotCacheDefinition1.xml"),
            ("input", "worksheet", "worksheets/sheet1.xml"),
        ),
        "xl/worksheets/sheet1.xml": worksheet(SALES),
        "xl/worksheets/sheet2.xml": worksheet(SUMMARY),
        "xl/worksheets/_rels/sheet2.xml.rels": relationships(
            ("report", "pivotTable", "../pivotTables/pivotTable1.xml"),
        ),
        "xl/pivotTables/_rels/pivotTable1.xml.rels": relationships(
            ("source", "pivotCacheDefinition", "../pivotCache/pivotCacheDefinition1.xml"),
        ),
        "xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels": relationships(
            ("rId1", "pivotCacheRecords", "pivotCacheRecords1.xml"),
        ),
    }
    with ZipFile(CALC) as original:
        for part in (REPORT, CACHE, RECORDS):
            files[part] = original.read(part).decode().replace(
                "http://schemas.openxmlformats.org/spreadsheetml/2006/main", SHEET
            ).replace("http://schemas.openxmlformats.org/officeDocument/2006/relationships", LINK)
    with ZipFile(ROOT / "pivot-strict.xlsx", "w") as archive:
        for name, xml in files.items():
            ElementTree.fromstring(xml)
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, xml.encode("utf-8"))


if __name__ == "__main__":
    build()
