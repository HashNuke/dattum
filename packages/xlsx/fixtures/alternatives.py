"""Add two controlled alternatives to each hand-authored Orders fixture."""

from pathlib import Path
from xml.etree import ElementTree
from zipfile import ZipFile, ZipInfo

HERE = Path(__file__).parent
MC = "http://schemas.openxmlformats.org/markup-compatibility/2006"
# Preserve the namespace in the original fixtures so regeneration is byte-for-byte stable.
FUTURE = "urn:dattam:synthetic:optional"


def alternatives(xml):
    # B1 uses the first understood choice. C1 must take its fallback.
    root = ElementTree.fromstring(xml)
    ns = root.tag[1:].split("}")[0]
    opening = (f'<mc:AlternateContent xmlns:mc="{MC}" '
               f'xmlns:s="{ns}" xmlns:x="{FUTURE}">')
    b = '<c r="B1"><v>5</v></c>'
    c = '<c r="C1"><f>B1*2</f><v>10</v></c>'
    assert xml.count(b) == xml.count(c) == 1
    revised = xml.replace(b, opening +
        '<mc:Choice Requires="x"><c r="B1"><v>91</v></c></mc:Choice>' +
        f'<mc:Choice Requires="s">{b}</mc:Choice>' +
        '<mc:Fallback><c r="B1"><v>37</v></c></mc:Fallback>' +
        '</mc:AlternateContent>')
    revised = revised.replace(c, opening +
        '<mc:Choice Requires="x"><c r="C1"><v>98</v></c></mc:Choice>' +
        f'<mc:Fallback>{c}</mc:Fallback></mc:AlternateContent>')
    ElementTree.fromstring(revised)
    return revised


def build(dialect):
    with ZipFile(HERE / f"dialect-{dialect}.xlsx") as source, \
            ZipFile(HERE / f"alternate-{dialect}.xlsx", "w") as archive:
        for name in source.namelist():
            data = source.read(name)
            if name == "xl/worksheets/sheet1.xml":
                data = alternatives(data.decode()).encode()
            entry = ZipInfo(name)
            entry.create_system = 3
            archive.writestr(entry, data)


if __name__ == "__main__":
    for profile in ("strict", "transitional"):
        build(profile)
