"""Reproduce the metadata-only variants of the two independent Orders controls.

All values are synthetic. Neither Office nor the Dattam writer produces these
fixtures. The otherwise unused path is a location hint, never a resource.
"""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo

HERE = Path(__file__).parent
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
OFFICE = "http://schemas.microsoft.com/office/spreadsheetml/"
URIS = {
    "ac": "2009/9/ac",
    "x14": "2009/9/main",
    "x15": "2010/11/main",
    "location": "2010/11/ac",
    "xr": "2014/revision",
    "xr2": "2015/revision2",
    "xr6": "2016/revision6",
    "xr10": "2016/revision10",
    "calc": "2018/calcfeatures",
}
SLICER = "{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}"
TIMELINE = "{9260A510-F301-46A8-8635-F512D64BE5F5}"
CALC = "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}"


def declarations(names):
    return " ".join(
        f'xmlns:{name}="{OFFICE}{URIS[name]}"' for name in names.split()
    )


def optional(names):
    return f'xmlns:mc="{MC}" {declarations(names)} mc:Ignorable="{names}"'


def uid(n):
    return "{00000000-0000-4000-8000-%012d}" % n


def metadata(name, content):
    if name == "xl/workbook.xml":
        # The Requires vocabulary differs from that of the child element.
        content = content.replace("<workbook ", f'<workbook {optional("xr xr2 xr6 xr10")} ')
        content = content.replace("  <sheets>", f"""  <mc:AlternateContent {declarations("x15")}>
    <mc:Choice Requires="x15">
      <location:absPath url="file:///synthetic/orders/" {declarations("location")}/>
    </mc:Choice>
  </mc:AlternateContent>
  <xr:revisionPtr revIDLastSave="0" documentId="synthetic" xr6:coauthVersionLast="1" xr6:coauthVersionMax="1" xr10:uidLastSave="{uid(1)}"/>
  <bookViews><workbookView xr2:uid="{uid(2)}"/></bookViews>
  <sheets>""")
        content = content.replace("</workbook>", f"""  <extLst>
    <ext uri="{CALC}" {declarations("calc")}>
      <calc:calcFeatures><calc:feature name="microsoft.com:RD"/></calc:calcFeatures>
    </ext>
  </extLst>
</workbook>""")
    elif name == "xl/styles.xml":
        content = content.replace("<styleSheet ", f'<styleSheet {optional("ac")} ')
        content = content.replace('<fonts count="1">', '<fonts count="1" ac:knownFonts="1">')
        content = content.replace("</styleSheet>", f"""  <extLst>
    <ext uri="{SLICER}" {declarations("x14")}>
      <x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"/>
    </ext>
    <ext uri="{TIMELINE}" {declarations("x15")}>
      <x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"/>
    </ext>
  </extLst>
</styleSheet>""")
    elif name == "xl/worksheets/sheet1.xml":
        content = content.replace("<worksheet ", f'<worksheet {optional("ac xr")} xr:uid="{uid(3)}" ')
        content = content.replace("  <sheetData>", """  <sheetFormatPr defaultRowHeight="15" ac:dyDescent="0.25"/>
  <sheetData>""")
        content = content.replace("<row ", '<row ac:dyDescent="0.25" ')
    ElementTree.fromstring(content)
    return content


def build(dialect):
    with ZipFile(HERE / f"dialect-{dialect}.xlsx") as source, \
            ZipFile(HERE / f"metadata-{dialect}.xlsx", "w") as archive:
        for name in source.namelist():
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, metadata(name, source.read(name).decode()).encode())


if __name__ == "__main__":
    for profile in ("strict", "transitional"):
        build(profile)
