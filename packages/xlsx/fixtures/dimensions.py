"""Write stale and exact worksheet range samples for each dialect.

Start from opening_tabs.py to preserve the reversed relationship order and
the opening tab. The dimensions files have a deliberately stale Catalog dimension.
The exact-ranges files also fill B3 so every c has a stored value.
"""
from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo


def build(dialect):
    source = Path(__file__).with_name(f"opening-{dialect}.xlsx")
    target = source.with_name(f"dimensions-{dialect}.xlsx")
    with ZipFile(source) as archive:
        parts = {name: archive.read(name).decode() for name in archive.namelist()}

    orders = "xl/worksheets/sheet1.xml"
    catalog = "xl/worksheets/sheet2.xml"
    labels = "xl/sharedStrings.xml"
    parts[orders] = parts[orders].replace(
        "  <sheetData>", '  <dimension ref="A1:E3"/>\n  <sheetData>'
    )
    # Catalog keeps Cocoa and Water, leaving five uses of four shared labels.
    parts[labels] = parts[labels].replace('count="6"', 'count="5"')
    opening = parts[catalog].split("  <sheetData>")[0]
    parts[catalog] = opening.replace(
        "  <sheetViews>", '  <dimension ref="A1"/>\n  <sheetViews>'
    ) + """  <sheetData>
    <row r="1"><c r="A1" t="s"><v>2</v></c></row>
    <row r="3"><c r="B3" s="1"/></row>
    <row r="9"><c r="F9" t="s"><v>3</v></c></row>
  </sheetData>
</worksheet>"""
    save(target, parts)

    # Filling the styled blank keeps each c paired with one stored value.
    # This isolates the dimension check from the blank-cell restriction.
    parts[catalog] = parts[catalog].replace(
        '<dimension ref="A1"/>', '<dimension ref="A1:F9"/>'
    ).replace('<c r="B3" s="1"/>', '<c r="B3" s="1"><v>0.125</v></c>')
    save(source.with_name(f"exact-ranges-{dialect}.xlsx"), parts)


def save(target, parts):
    with ZipFile(target, "w") as archive:
        for name, xml in parts.items():
            ElementTree.fromstring(xml)
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, xml.encode("utf-8"))


if __name__ == "__main__":
    build("strict")
    build("transitional")
