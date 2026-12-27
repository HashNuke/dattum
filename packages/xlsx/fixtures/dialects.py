"""Rebuild two synthetic SpreadsheetML inputs without using a Dattum writer."""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo

PACKAGE = "http://schemas.openxmlformats.org/package/2006/"
MIME = "application/vnd.openxmlformats-officedocument.spreadsheetml."
STRICT = "http://purl.oclc.org/ooxml/spreadsheetml/main"
TRANSITIONAL = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def build(profile, markup, rel, prefix):
    path = Path(__file__).with_name(f"dialect-{profile}.xlsx")
    with ZipFile(path, "w") as archive:

        def part(name, xml):
            ElementTree.fromstring(xml)
            entry = ZipInfo(name)
            entry.create_system = 3  # Pin header bytes even on Windows.
            archive.writestr(entry, xml.encode("utf-8"))

        part("[Content_Types].xml", f"""<Types xmlns="{PACKAGE}content-types">
  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
  <Override PartName="/xl/workbook.xml" ContentType="{MIME}sheet.main+xml"/>
  <Override PartName="/xl/worksheets/sheet1.xml" ContentType="{MIME}worksheet+xml"/>
  <Override PartName="/xl/styles.xml" ContentType="{MIME}styles+xml"/>
  <Override PartName="/xl/sharedStrings.xml" ContentType="{MIME}sharedStrings+xml"/>
</Types>""")
        part("_rels/.rels", f"""<Relationships xmlns="{PACKAGE}relationships">
  <Relationship Id="book" Type="{rel}/officeDocument" Target="xl/workbook.xml"/>
</Relationships>""")
        part("xl/workbook.xml", f"""<workbook xmlns="{markup}" xmlns:{prefix}="{rel}" conformance="{profile}">
  <sheets><sheet name="Orders" sheetId="1" {prefix}:id="first"/></sheets>
</workbook>""")
        part("xl/_rels/workbook.xml.rels", f"""<Relationships xmlns="{PACKAGE}relationships">
  <Relationship Id="first" Type="{rel}/worksheet" Target="worksheets/sheet1.xml"/>
  <Relationship Id="labels" Type="{rel}/sharedStrings" Target="sharedStrings.xml"/>
  <Relationship Id="formats" Type="{rel}/styles" Target="styles.xml"/>
</Relationships>""")
        part("xl/sharedStrings.xml", f"""<sst xmlns="{markup}" count="1" uniqueCount="1">
  <si><t>Coffee</t></si>
</sst>""")
        part("xl/styles.xml", f"""<styleSheet xmlns="{markup}">
  <fonts count="1"><font><sz val="11"/><name val="Calibri"/></font></fonts>
  <fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill></fills>
  <borders count="1"><border/></borders>
  <cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
  <cellXfs count="2">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>
    <xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>
  </cellXfs>
  <cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>
</styleSheet>""")
        # These two values must survive a dialect change unmodified.
        part("xl/worksheets/sheet1.xml", f"""<worksheet xmlns="{markup}">
  <sheetData>
    <row r="1">
      <c r="A1" t="s"><v>0</v></c>
      <c r="B1"><v>5</v></c>
      <c r="C1"><f>B1*2</f><v>10</v></c>
      <c r="D1" t="b"><v>1</v></c>
      <c r="E1" s="1"><v>0.125</v></c>
    </row>
    <row r="2">
      <c r="A2" t="inlineStr"><is><t>{STRICT}</t></is></c>
      <c r="B2" t="inlineStr"><is><t>{TRANSITIONAL}</t></is></c>
    </row>
  </sheetData>
</worksheet>""")


if __name__ == "__main__":
    build("strict", STRICT, "http://purl.oclc.org/ooxml/officeDocument/relationships", "via")
    build("transitional", TRANSITIONAL,
          "http://schemas.openxmlformats.org/officeDocument/2006/relationships", "r")
