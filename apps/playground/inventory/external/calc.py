"""Evaluate fixed, independently generated comparisons in local Calc.

Calc receives a new flat document containing only typed operands, a numeric
row ID and the allowlisted comparison templates below. No original workbook,
formula, filename or external reference is loaded into the office process.
"""

import math
import os
import re
import subprocess
import xml.etree.ElementTree as ET
from pathlib import Path
from tempfile import TemporaryDirectory

from flat import NS, OF, O, P, T, require
from openpyxl import load_workbook


def number(value):
    return type(value) in (float, int) and math.isfinite(value)


def put(row, value):
    if number(value):
        ET.SubElement(
            row, T + "table-cell", {O + "value-type": "float", O + "value": str(value)}
        )
    else:
        require(type(value) == str and 1 <= len(value) <= 32767)
        # XML 1.0 character repertoire. An escaped surrogate is still invalid.
        require(
            all(
                c in "\t\r\n"
                or 32 <= ord(c) <= 0xD7FF
                or 0xE000 <= ord(c) <= 0xFFFD
                or ord(c) >= 0x10000
                for c in value
            )
        )
        cell = ET.SubElement(
            row,
            T + "table-cell",
            {O + "value-type": "string", O + "string-value": value},
        )
        ET.SubElement(cell, P + "p").text = value


def build(pairs):
    """Emit data cells as XML data, never as templates or expression text."""
    require(len(pairs) <= 60000)
    for prefix, name in (("office", "office"), ("table", "table"), ("text", "text")):
        ET.register_namespace(prefix, NS + name + ":1.0")
    doc = ET.Element(
        O + "document",
        {
            O + "version": "1.3",
            O + "mimetype": "application/vnd.oasis.opendocument.spreadsheet",
            "xmlns:of": OF,
        },
    )
    sheet = ET.SubElement(ET.SubElement(doc, O + "body"), O + "spreadsheet")
    ET.SubElement(
        sheet,
        T + "calculation-settings",
        {T + "case-sensitive": "false", T + "precision-as-shown": "false"},
    )
    table = ET.SubElement(sheet, T + "table", {T + "name": "Checks"})
    for n, item in enumerate(pairs, 1):
        a, b, rule, digits = (item[k] for k in ("left", "right", "rule", "digits"))
        numeric = number(a) and number(b)
        row = ET.SubElement(table, T + "table-row")
        put(row, a)
        put(row, b)
        expression = f"of:=[.A{n}]=[.B{n}]"
        if rule == "equal":
            require(digits is None and (numeric or type(a) == type(b) == str))
        else:
            require(numeric and rule in ("round", "significant"))
            require(type(digits) == int and 1 <= digits <= 15)
            op = "ROUND" if rule == "round" else "ORG.LIBREOFFICE.ROUNDSIG"
            expression = f"of:={op}([.A{n}];{digits})={op}([.B{n}];{digits})"
        ET.SubElement(row, T + "table-cell", {T + "formula": expression})
        put(row, n)
    return ET.tostring(doc, encoding="utf-8", xml_declaration=True)


def evaluate(pairs):
    """Use a fresh profile and discard every artifact after each batch."""
    exe = os.environ.get("DATTAM_SOFFICE", "soffice")
    controls = [
        {"rule": "equal", "left": 7, "right": 7, "digits": None},
        {"rule": "equal", "left": "x", "right": "Y", "digits": None},
        {"rule": "round", "left": -1.25, "right": -1.3, "digits": 1},
        {"rule": "significant", "left": 1.23, "right": 1.24, "digits": 3},
    ]
    with TemporaryDirectory(prefix="dattam-calc-") as directory:
        root = Path(directory)
        data = root / "controls.fods"
        data.write_bytes(build(controls + pairs))

        def execute(*args):
            return subprocess.run(
                [
                    exe,
                    "-env:UserInstallation=" + (root / "profile").as_uri(),
                    "--headless",
                    "--norestore",
                    "--nologo",
                    "--nodefault",
                    "--nofirststartwizard",
                    *args,
                ],
                cwd=root,
                stdin=subprocess.DEVNULL,
                stderr=subprocess.DEVNULL,
                stdout=subprocess.PIPE,
                timeout=60,
                check=True,
            )

        version = execute("--version").stdout.decode("utf-8")
        release = re.search(r"LibreOffice (\d+\.\d+\.\d+(?:\.\d+)?)", version)
        require(release)
        execute("--convert-to", "xlsx", "--outdir", str(root), str(data))
        book = load_workbook(root / "controls.xlsx", data_only=True, read_only=True)
        try:
            require(book.sheetnames == ["Checks"])
            values = []
            for n, row in enumerate(book.active.iter_rows(values_only=True), 1):
                _, _, value, index = row
                require(index == n and type(value) == bool)
                values.append(value)
            require(
                len(values) == len(pairs) + len(controls)
                and values[:4] == [True, False, True, False]
            )
        finally:
            book.close()
        return release[1], values[4:]
