"""Rebuild two Orders files with labels referenced by two worksheets.

No Dattum code participates. The ordinary dialect pair provides the package
shell and number formats. All label assignments and formula results are fixed.
"""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo


def build(mode):
    source = Path(__file__).with_name(f"dialect-{mode}.xlsx")
    target = source.with_name(f"labels-{mode}.xlsx")
    with ZipFile(source) as archive:
        parts = {k: archive.read(k).decode("utf-8") for k in archive.namelist()}

    book = "xl/workbook.xml"
    labels = "xl/sharedStrings.xml"
    first = "xl/worksheets/sheet1.xml"
    other = "xl/worksheets/sheet2.xml"
    rels = "xl/_rels/workbook.xml.rels"
    types = "[Content_Types].xml"
    namespace = ElementTree.fromstring(parts[book]).tag[1:].split("}")[0]
    prefix = "via" if mode == "strict" else "r"
    relationship = ElementTree.fromstring(parts[rels])[0].get("Type")
    content = "application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"
    parts[types] = parts[types].replace(
        "</Types>", f'  <Override PartName="/{other}" ContentType="{content}"/>\n</Types>'
    )
    parts[rels] = parts[rels].replace(
        "</Relationships>",
        f'  <Relationship Id="other" Type="{relationship}" Target="worksheets/sheet2.xml"/>\n</Relationships>',
    )
    parts[book] = parts[book].replace(
        "</sheets>", f'<sheet name="Catalog" sheetId="2" {prefix}:id="other"/></sheets>'
    )
    parts[labels] = f"""<sst xmlns="{namespace}" count="6" uniqueCount="4">
  <si><t>Coffee</t></si>
  <si><t>Tea</t></si>
  <si><t>Cocoa</t></si>
  <si><t>W&#97;ter</t></si>
</sst>"""
    # Orders A1, Orders A2 and Catalog A3 all read from the same item.
    parts[first] = parts[first].split('    <row r="2">')[0] + """    <row r="2">
      <c r="A2" t="s"><v>0</v></c>
      <c r="B2"><v>8</v></c>
      <c r="C2"><f>B2*2</f><v>16</v></c>
    </row>
    <row r="3">
      <c r="A3" t="s"><v>1</v></c>
      <c r="B3"><v>6</v></c>
      <c r="C3"><f>B3*2</f><v>12</v></c>
    </row>
  </sheetData>
</worksheet>"""
    parts[other] = f"""<worksheet xmlns="{namespace}">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>2</v></c>
      <c r="B1"><v>2</v></c>
      <c r="C1"><f>B1*3</f><v>6</v></c>
      <c r="D1"><f>C1+2</f><v>8</v></c>
    </row>
    <row r="2"><c r="A2" t="s"><v>3</v></c></row>
    <row r="3"><c r="A3" t="s"><v>0</v></c></row>
  </sheetData>
</worksheet>"""
    with ZipFile(target, "w") as archive:
        for name, xml in parts.items():
            ElementTree.fromstring(xml)
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, xml.encode("utf-8"))


if __name__ == "__main__":
    build("strict")
    build("transitional")
