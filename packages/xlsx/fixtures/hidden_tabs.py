"""Write the two pairs of four-sheet visibility fixtures without an XLSX library.

Their selected tab, relationship order, first visible tab and numeric IDs
are deliberately different. The second pair includes cross-sheet formulas.
All answers are independently enumerated for comparison with Calc.
"""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo

SHEETS = (
    ("Rates", 61, "tax", "hidden", "Duty", 3, 6, "Orders!B2*2", 10),
    ("Orders", 7, "source", None, "Coffee", 5, 10, "Internal!B2+B2", 12),
    ("Internal", 99, "margin", "veryHidden", "Adjustment", 7, 14, "B2*2", 14),
    ("Catalog", 13, "active", "visible", "Cocoa", 11, 22, "Rates!C2+B2", 21),
)
OPC = "http://schemas.openxmlformats.org/package/2006/"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def build(dialect, links):
    strict = dialect == "strict"
    ns = (
        "http://purl.oclc.org/ooxml/spreadsheetml/main"
        if strict else "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    )
    rel = (
        "http://purl.oclc.org/ooxml/officeDocument/relationships"
        if strict else "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    )
    parts = {}
    types = [
        f'<Types xmlns="{OPC}content-types">',
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
        f'<Override PartName="/xl/workbook.xml" ContentType="{MIME}sheet.main+xml"/>',
    ]
    parts["_rels/.rels"] = (
        f'<Relationships xmlns="{OPC}relationships">'
        f'<Relationship Id="main" Target="xl/workbook.xml" Type="{rel}/officeDocument"/>'
        '</Relationships>'
    )
    declaration = ' conformance="strict"' if strict else ""
    book = [
        f'<workbook xmlns="{ns}" xmlns:r="{rel}"{declaration}>',
        '<bookViews><workbookView firstSheet="1" activeTab="3"/></bookViews>',
        '<sheets>',
    ]
    relationships = []
    for i, record in enumerate(SHEETS, 1):
        name, uid, rid, state, word, number, local, formula, result = record
        if not links:
            formula, result = "B2*2", local
        status = f' state="{state}"' if state else ""
        book.append(f'<sheet name="{name}" sheetId="{uid}" r:id="{rid}"{status}/>')
        path = f"worksheets/sheet{i}.xml"
        types.append(f'<Override PartName="/xl/{path}" ContentType="{MIME}worksheet+xml"/>')
        relationships.append(f'<Relationship Id="{rid}" Target="{path}" Type="{rel}/worksheet"/>')
        selected = (
            '<sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>'
            if i == 4 else ""
        )
        parts["xl/" + path] = (
            f'<worksheet xmlns="{ns}">{selected}<sheetData>'
            f'<row r="1"><c r="A1" t="inlineStr"><is><t>{word}</t></is></c></row>'
            f'<row r="2"><c r="B2"><v>{number}</v></c>'
            f'<c r="C2"><f>{formula}</f><v>{result}</v></c></row>'
            '</sheetData></worksheet>'
        )
    parts["[Content_Types].xml"] = "\n".join(types + ["</Types>"])
    parts["xl/workbook.xml"] = "\n".join(book + ["</sheets>", "</workbook>"])
    parts["xl/_rels/workbook.xml.rels"] = "\n".join([
        f'<Relationships xmlns="{OPC}relationships">',
        *(relationships[i] for i in [3, 0, 2, 1]),
        "</Relationships>",
    ])
    stem = "hidden-links" if links else "hidden"
    with ZipFile(Path(__file__).with_name(f"{stem}-{dialect}.xlsx"), "w") as archive:
        for path, xml in sorted(parts.items()):
            ElementTree.fromstring(xml)
            entry = ZipInfo(path)
            entry.create_system = 3
            archive.writestr(entry, xml.encode("utf-8"))


if __name__ == "__main__":
    for profile in ["strict", "transitional"]:
        for cross_sheet in [False, True]:
            build(profile, cross_sheet)
