# /// script
# requires-python = ">=3.11"
# dependencies = ["openpyxl==3.1.5"]
# ///
"""Independent cell projection for pinned original and Excel-saved XLSX fixtures.

Use raw XML types so dates stay serials, errors differ from strings and missing
cache entries remain distinct from empty strings. openpyxl expands shared A1
formulas independently of the Dattum reader. The modified ZIP is an internal
negative control. The original source files are never written.
"""

import hashlib
import json
import math
import posixpath
import re
import sys
import xml.etree.ElementTree as ET
from io import BytesIO
from pathlib import Path
from zipfile import ZIP_DEFLATED, ZipFile

from openpyxl.formula.translate import Translator
from openpyxl.utils.cell import get_column_letter, range_boundaries

S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
P = "{http://schemas.openxmlformats.org/package/2006/relationships}"
CELL = re.compile(rb"<c(?P<attrs>\s+[^>]*?)(?P<body>/>|>.*?</c>)", re.DOTALL)
VALUE = re.compile(rb'<v(?:\s+xml:space="preserve")?(?:/>|>.*?</v>)', re.DOTALL)
MAX_AREA = 1_000_000


class ProjectionError(ValueError):
    """Stop the measurement if the independent representation is ambiguous."""


def require(ok):
    if not ok:
        raise ProjectionError("unexpected reference fixture")


def checked_bounds(ref):
    left, top, right, bottom = range_boundaries(ref)
    require(
        1 <= left <= right <= 16384
        and 1 <= top <= bottom <= 1048576
        and (right - left + 1) * (bottom - top + 1) <= MAX_AREA
    )
    return left, top, right, bottom


def rectangle(ref):
    left, top, right, bottom = checked_bounds(ref)
    for row in range(top, bottom + 1):
        for col in range(left, right + 1):
            yield f"{get_column_letter(col)}{row}"


def label(element):
    """Read plain and rich strings without phonetic annotations."""
    direct = element.findtext(S + "t")
    text = (
        direct
        if direct is not None
        else "".join(n.text or "" for n in element.findall(f"{S}r/{S}t"))
    )
    return spreadsheet_text(text)


def spreadsheet_text(text):
    """Expand ST_Xstring once, leaving escaped literal underscores intact."""
    return re.sub(r"_x([0-9A-Fa-f]{4})_", lambda m: chr(int(m[1], 16)), text)


def rich_errors(archive):
    """Resolve the pinned files' rich errors before consulting old fallbacks.

    MS-XLSX §2.3.6.1.3. A one-based vm selects a block, then zero-based
    future metadata and rich value indices lead to a structure. The errorType
    field can appear anywhere in that structure.
    """
    rd = "{http://schemas.microsoft.com/office/spreadsheetml/2017/richdata}"
    if "xl/richData/rdrichvalue.xml" not in archive.namelist():
        return {}
    meta = ET.fromstring(archive.read("xl/metadata.xml"))
    types = meta.findall(f"{S}metadataTypes/{S}metadataType")
    future = meta.findall(f"{S}futureMetadata[@name='XLRICHVALUE']/{S}bk")
    values = ET.fromstring(archive.read("xl/richData/rdrichvalue.xml")).findall(
        rd + "rv"
    )
    structures = ET.fromstring(
        archive.read("xl/richData/rdrichvaluestructure.xml")
    ).findall(rd + "s")
    table = {}
    for vm, block in enumerate(meta.findall(f"{S}valueMetadata/{S}bk"), 1):
        (entry,) = block.findall(S + "rc")
        type_id = int(entry.attrib["t"]) - 1
        require(
            0 <= type_id < len(types) and types[type_id].get("name") == "XLRICHVALUE"
        )
        key = int(entry.attrib["v"])
        require(0 <= key < len(future))
        (binding,) = future[key].iter(rd + "rvb")
        i = int(binding.attrib["i"])
        require(0 <= i < len(values))
        value = values[i]
        j = int(value.attrib["s"])
        require(0 <= j < len(structures) and structures[j].get("t") == "_error")
        (position,) = (
            n
            for n, field in enumerate(structures[j].findall(rd + "k"))
            if field.get("n") == "errorType" and field.get("t") == "i"
        )
        code = value.findall(rd + "v")[position].text
        # These are the only codes observed across v1. Skip the optional
        # fb text when indexing v. Unknown new codes invalidate the run.
        errors = {
            "8": "#SPILL!",
            "13": "#CALC!",
            "11": "#UNKNOWN!",
            "2": "#VALUE!",
            "4": "#NAME?",
            "6": "#N/A",
            "14": "#BUSY!",
        }
        require(code in errors)
        table[vm] = errors[code]
    return table


def scalar(cell, strings, rich):
    kind = cell.get("t", "n")
    if "vm" in cell.attrib:
        require(kind == "e")
        return {"error": rich[int(cell.attrib["vm"])]}
    if kind == "inlineStr":
        return label(cell.find(S + "is"))
    require(kind in ("n", "b", "str", "s", "e"))
    value = cell.find(S + "v")
    if value is None:
        return None
    if kind == "str":
        return spreadsheet_text(value.text or "")
    if not value.text:
        return None
    raw = value.text
    if kind == "s":
        require(0 <= int(raw) < len(strings))
        return strings[int(raw)]
    if kind == "b":
        require(raw in ("0", "1"))
        return raw == "1"
    if kind == "e":
        return {"error": raw}
    n = float(raw)
    require(math.isfinite(n))
    return n


def rewrite(xml, targets):
    """Change only the relevant cache types and values. Re-serializing a
    worksheet would also rewrite prefix declarations used by MCE directives."""
    remaining = targets.copy()

    def replace(match):
        attrs = match["attrs"]
        address = re.search(rb'\sr="([A-Z]+[0-9]+)"', attrs)
        if not address or address[1].decode() not in remaining:
            return match[0]
        boolean = remaining.pop(address[1].decode())
        attrs = re.sub(rb'\s(?:t|vm)="[^"]+"', b"", attrs)
        kind, number = (b"n", b"-900000007") if boolean else (b"b", b"1")
        body, n = VALUE.subn(b"<v>" + number + b"</v>", match["body"])
        require(n == 1)
        return b"<c" + attrs + b' t="' + kind + b'"' + body

    modified = CELL.sub(replace, xml)
    require(not remaining)
    return modified


def sheet_projection(xml, strings, rich):
    cells = ET.fromstring(xml).findall(f"{S}sheetData/{S}row/{S}c")
    require(len(cells) <= MAX_AREA)
    owners = {}
    arrays = []
    children = set()
    for cell in cells:
        f = cell.find(S + "f")
        if f is None:
            continue
        kind = f.get("t", "normal")
        require(kind in ("normal", "shared", "array"))
        at = cell.attrib["r"]
        if kind == "shared" and f.text:
            group = f.attrib["si"]
            require(group not in owners)
            bounds = checked_bounds(f.attrib["ref"])
            # The si and cell bearing the definition determine the origin.
            left, top, right, bottom = bounds
            x, y, _, _ = range_boundaries(at)
            require(left <= x <= right and top <= y <= bottom)
            owners[group] = (bounds, Translator("=" + f.text, origin=at))
        if kind == "array":
            ref = f.attrib["ref"]
            arrays.append(ref)
            locations = rectangle(ref)
            require(next(locations) == at)
            for loc in locations:
                require(loc not in children and len(children) < MAX_AREA)
                children.add(loc)
    targets = {}
    values = {}
    seen = set()
    for cell in cells:
        at = cell.attrib["r"]
        require(at not in seen)
        seen.add(at)
        value = scalar(cell, strings, rich)
        f = cell.find(S + "f")
        if f is not None and at in children:
            # Excel can attach an empty recalculation marker to spill output.
            require(not f.text and f.attrib == {"ca": "1"})
            f = None
        if f is not None:
            text = f.text
            if f.get("t") == "shared" and not text:
                group = f.attrib["si"]
                require(group in owners)
                (left, top, right, bottom), t = owners[group]
                x, y, _, _ = range_boundaries(at)
                require(left <= x <= right and top <= y <= bottom)
                text = t.translate_formula(at)[1:]
            require(bool(text))
            record = {"formula": text}
            if value is not None:
                record["cached"] = value
            values[at] = record
        elif value is not None:
            values[at] = value
        if (f is not None or at in children) and value is not None:
            targets[at] = isinstance(value, bool)
    modified = rewrite(xml, targets)
    return (
        {
            "cells": list(values.items()),
            "arrays": arrays,
            "followers": sorted(children),
        },
        modified,
        len(targets),
    )


def project(data):
    """Return one independent projection and a cache-poisoned control ZIP."""
    output = BytesIO()
    result = {"sheets": [], "poisoned": 0}
    changes = {}
    with ZipFile(BytesIO(data)) as archive:
        require(sum(item.file_size for item in archive.infolist()) <= 256 * 1024 * 1024)
        rels = ET.fromstring(archive.read("xl/_rels/workbook.xml.rels"))
        paths = {
            rel.attrib["Id"]: posixpath.normpath(
                posixpath.join("xl", rel.attrib["Target"])
            ).lstrip("/")
            for rel in rels.findall(P + "Relationship")
            if rel.get("Type") == R + "/worksheet"
            and rel.get("TargetMode", "Internal") == "Internal"
        }
        book = ET.fromstring(archive.read("xl/workbook.xml"))
        # A cell projection cannot prove equality of external inputs or
        # named expressions. A calcId alone only identifies a calculation
        # engine. Treat other calculation choices conservatively.
        calculation = book.find(S + "calcPr")
        result["unmodelled"] = (
            book.find(S + "definedNames") is not None
            or book.find(S + "externalReferences") is not None
            or any(
                name.startswith(("xl/tables/", "xl/externalLinks/"))
                for name in archive.namelist()
            )
            or (calculation is not None and bool(set(calculation.attrib) - {"calcId"}))
        )
        properties = book.find(S + "workbookPr")
        result["dateSystem"] = (
            1904
            if properties is not None and properties.get("date1904") in ("1", "true")
            else 1900
        )
        rich = rich_errors(archive)
        strings = []
        if "xl/sharedStrings.xml" in archive.namelist():
            strings = [
                label(node)
                for node in ET.fromstring(archive.read("xl/sharedStrings.xml")).findall(
                    S + "si"
                )
            ]
        for item in book.findall(f"{S}sheets/{S}sheet"):
            path = paths[item.attrib[f"{{{R}}}id"]]
            require(path not in changes)
            view, changed, count = sheet_projection(archive.read(path), strings, rich)
            changes[path] = changed
            result["sheets"].append({"name": item.attrib["name"], **view})
            result["poisoned"] += count
        require(result["sheets"])
        with ZipFile(output, "w", compression=ZIP_DEFLATED) as other:
            for info in archive.infolist():
                key = info.filename
                other.writestr(
                    key, changes[key] if key in changes else archive.read(info)
                )
    return result, output.getvalue()


def prepare(request, folder, i):
    data = Path(request["path"]).read_bytes()
    require(hashlib.sha256(data).hexdigest() == request["digest"])
    projection, control = project(data)
    projection["inputDigest"] = request["digest"]
    projection["controlDigest"] = hashlib.sha256(control).hexdigest()
    payload = json.dumps(projection, allow_nan=False).encode("utf-8")
    (folder / f"{i}.json").write_bytes(payload)
    (folder / f"{i}.xlsx").write_bytes(control)
    return hashlib.sha256(payload).hexdigest()


if __name__ == "__main__":
    # The caller owns a private temporary directory and erases it on exit.
    directory = Path(sys.argv[1])
    for n, line in enumerate(sys.stdin):
        try:
            print(prepare(json.loads(line), directory, n), flush=True)
        except Exception as error:  # noqa: BLE001 - prevent excerpts in diagnostics
            print(f"failed {n} ({type(error).__name__})", flush=True)
            sys.exit(1)
