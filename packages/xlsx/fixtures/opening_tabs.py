"""Build two all-visible workbooks that open on the second sheet.

The start part lists Orders first. Neither relationship order, firstSheet nor
either file-local sheet ID can be used to resolve the opening tab directly.
"""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo


def build(dialect):
    source = Path(__file__).with_name(f"labels-{dialect}.xlsx")
    target = source.with_name(f"opening-{dialect}.xlsx")
    with ZipFile(source) as archive:
        parts = {k: archive.read(k).decode("utf-8") for k in archive.namelist()}

    book = "xl/workbook.xml"
    rels = "xl/_rels/workbook.xml.rels"
    catalog = "xl/worksheets/sheet2.xml"
    parts[book] = (
        parts[book]
        .replace("  <sheets>", '  <bookViews><workbookView firstSheet="0" activeTab="1"/></bookViews>\n  <sheets>')
        .replace('sheetId="1"', 'sheetId="74"')
        .replace('sheetId="2"', 'sheetId="19"')
    )
    lines = parts[rels].splitlines()
    assert 'Id="first"' in lines[1] and 'Id="other"' in lines[-2]
    lines[1], lines[-2] = lines[-2], lines[1]
    parts[rels] = "\n".join(lines)
    parts[catalog] = parts[catalog].replace(
        "  <sheetData>",
        '  <sheetViews><sheetView workbookViewId="0" tabSelected="1"/></sheetViews>\n  <sheetData>',
    )
    with ZipFile(target, "w") as archive:
        for name, xml in parts.items():
            ElementTree.fromstring(xml)
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, xml.encode("utf-8"))


if __name__ == "__main__":
    build("strict")
    build("transitional")
