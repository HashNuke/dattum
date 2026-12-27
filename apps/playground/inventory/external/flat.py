"""Read-only expectations for the pinned LibreOffice function sheets.

This is a developer reference extractor. It neither evaluates OpenFormula nor
loads a spreadsheet into an office program. Only the requested A:C coordinates
are visited, even when a row represents a million empty rows.
"""

import math
import re
import xml.etree.ElementTree as ET
from bisect import bisect_left
from collections import defaultdict
from io import BytesIO

NS = "urn:oasis:names:tc:opendocument:xmlns:"
O = "{" + NS + "office:1.0}"
T = "{" + NS + "table:1.0}"
P = "{" + NS + "text:1.0}"
OF = NS + "of:1.2"
LIMIT = 2_000_000


class FlatError(ValueError):
    """The known document layout or its resource envelope changed."""


def require(ok):
    if not ok:
        raise FlatError("Unexpected flat spreadsheet input")


def document(data):
    require(len(data) <= 16 * 1024 * 1024)
    # Pinned fixtures are UTF-8. Reject alternative encodings, DTDs and
    # entity declarations before any XML or namespace processing.
    text = data.decode("utf-8-sig")
    require("\x00" not in text and "<!DOCTYPE" not in text and "<!ENTITY" not in text)
    namespaces = [{}]
    pending = {}
    formulas = {}
    parser = ET.iterparse(BytesIO(data), events=("start", "end", "start-ns"))
    elements = 0
    for event, item in parser:
        if event == "start-ns":
            pending[item[0]] = item[1]
        elif event == "start":
            elements += 1
            require(elements <= 300000 and len(namespaces) < 96)
            namespaces.append(namespaces[-1] | pending if pending else namespaces[-1])
            pending = {}
            raw = item.get(T + "formula")
            if raw is not None:
                prefix, sep, expression = raw.partition(":=")
                formulas[item] = (
                    expression if sep and namespaces[-1].get(prefix) == OF else None
                )
        else:
            namespaces.pop()
    root = parser.root
    require(
        root.tag == O + "document" and root.get(O + "version") in {"1.2", "1.3", "1.4"}
    )
    body = root.findall(O + "body/" + O + "spreadsheet")
    require(len(body) == 1)
    return body[0], formulas


def positive(cell, key, maximum=LIMIT):
    raw = cell.get(key, "1")
    require(re.fullmatch(r"[1-9][0-9]{0,8}", raw) and int(raw) <= maximum)
    return int(raw)


def rows(element):
    for child in element:
        if child.tag == T + "table-row":
            yield child
        elif child.tag in {
            T + "table-rows",
            T + "table-header-rows",
            T + "table-row-group",
        }:
            yield from rows(child)


def paragraph(element):
    parts = [element.text or ""]
    for child in element:
        if child.tag == P + "span":
            parts.append(paragraph(child))
        elif child.tag == P + "s":
            parts.append(" " * positive(child, P + "c", 32767))
        elif child.tag == P + "tab":
            parts.append("\t")
        elif child.tag == P + "line-break":
            parts.append("\n")
        else:
            raise ValueError
        parts.append(child.tail or "")
    text = "".join(parts)
    require(len(text) <= 32767)
    return text


def literal(cell):
    kind = cell.get(O + "value-type")
    if kind in {"date", "time", "currency"}:
        return {"role": kind}
    if not kind:
        return {"role": "missing"}
    try:
        if kind in {"float", "percentage"}:
            token = cell.attrib[O + "value"]
            if not re.fullmatch(
                r"[+-]?(?:[0-9]+(?:\.[0-9]*)?|\.[0-9]+)(?:[Ee][+-]?[0-9]+)?", token
            ):
                raise ValueError
            value = float(token)
            if not math.isfinite(value):
                raise ValueError
        elif kind == "boolean":
            value = {"false": False, "0": False, "true": True, "1": True}[
                cell.attrib[O + "boolean-value"]
            ]
        elif kind == "string":
            value = cell.get(O + "string-value")
            if value is None:
                paras = cell.findall(P + "p")
                if not paras:
                    raise ValueError
                value = "\n".join(paragraph(p) for p in paras)
            require(len(value) <= 32767)
        else:
            raise ValueError
    except (ValueError, KeyError):
        return {"role": "value"}
    return {"role": "literal", "value": value}


# Only the small audited family of comparisons is recognized. Coordinates
# are parsed individually so a helper pointing into the next row cannot pass.
REFERENCE = re.compile(
    r"\[(?:\$?([A-Za-z_][A-Za-z0-9_]*))?\.\$?([AB])\$?([1-9][0-9]{0,6})\]"
)


def rule(expression, sheet, index):
    def local(match):
        if (match[1] and match[1] != sheet) or int(match[3]) != index:
            return "?"
        return "@" + match[2]

    # The sentinels must only come from the reference substitution.
    if "@" in expression:
        return None
    check = REFERENCE.sub(local, expression)
    if check.startswith("(") and check.endswith(")"):
        check = check[1:-1]
    if check in {"@A=@B", "@B=@A"}:
        return {"rule": "equal"}
    if check == "ISERROR(@A)":
        return {"rule": "iserror"}
    match = re.fullmatch(
        r"(ROUND|ORG\.LIBREOFFICE\.ROUNDSIG)\(@([AB]);([1-9]|1[0-5])\)=\1\(@([AB]);\3\)",
        check,
    )
    if match and match[2] != match[4]:
        return {
            "rule": "round" if match[1] == "ROUND" else "significant",
            "digits": int(match[3]),
        }
    return None


def classify(cells, formulas, sheet, index):
    a, b, c = cells
    if a is None or a not in formulas:
        return {"role": "coordinate"}
    if not formulas[a] or (c in formulas and not formulas[c]):
        return {"role": "language"}
    comparison = rule(formulas[c], sheet, index) if c in formulas else None
    if comparison and comparison["rule"] == "iserror":
        return {"role": "predicate", **comparison}
    if b in formulas:
        value = formulas[b]
        if value and re.fullmatch(
            r"(?:TRUE\(\)|FALSE\(\)|#N/A|#[A-Z0-9/]+[!?])", value
        ):
            return {"role": "constant"}
        return {"role": "computed"}
    if c not in formulas:
        return {"role": "no-check"}
    if not comparison:
        return {"role": "helper"}
    if b is None:
        return {"role": "missing"}
    answer = literal(b)
    if answer["role"] == "literal":
        return {**answer, **comparison}
    return answer


def scan(sheet, targets, formulas):
    result = {}
    locations = sorted(targets)
    name = sheet.get(T + "name")
    current = 1
    matrix_end = 0
    for row in rows(sheet):
        end = current + positive(row, T + "number-rows-repeated")
        require(end <= LIMIT + 1)
        cells = [None] * 3
        column = 0
        repeated = False
        for cell in row:
            if cell.tag not in {T + "table-cell", T + "covered-table-cell"}:
                continue
            copies = positive(cell, T + "number-columns-repeated")
            if column < 3:
                for i in range(column, min(3, column + copies)):
                    cells[i] = cell
                if cell in formulas and (copies != 1 or end != current + 1):
                    repeated = True
                if any(
                    T + k in cell.attrib
                    for k in (
                        "number-matrix-rows-spanned",
                        "number-matrix-columns-spanned",
                    )
                ):
                    matrix_end = max(
                        matrix_end,
                        end - 2 + positive(cell, T + "number-matrix-rows-spanned"),
                    )
            column += copies
            if column >= 3:
                break
        for index in locations[
            bisect_left(locations, current) : bisect_left(locations, end)
        ]:
            if index <= matrix_end:
                value = {"role": "matrix"}
            elif repeated:
                value = {"role": "repeated"}
            elif any(
                x is not None and x.tag == T + "covered-table-cell" for x in cells
            ):
                value = {"role": "covered"}
            else:
                value = classify(cells, formulas, name, index)
            result[index] = value
        current = end
    return result


def extract(data, coordinates):
    """Match exact names and cells. Formula results in A and C are ignored."""
    root, formulas = document(data)
    desired = defaultdict(set)
    keys = []
    for sheet, ref in coordinates:
        require(re.fullmatch("A[1-9][0-9]{0,6}", ref))
        index = int(ref[1:])
        require(index not in desired[sheet])
        desired[sheet].add(index)
        keys.append((sheet, index))
    settings = root.find(T + "calculation-settings")
    if settings is not None and (
        settings.get(T + "precision-as-shown", "false") != "false"
        or settings.get(T + "case-sensitive", "false") != "false"
        or settings.find(T + "null-date") is not None
    ):
        return [{"role": "settings"} for _ in keys]
    answers = {}
    for table in root.findall(T + "table"):
        name = table.get(T + "name")
        require(name and name not in answers)
        answers[name] = scan(table, desired[name], formulas) if name in desired else {}
    return [answers.get(name, {}).get(n, {"role": "coordinate"}) for name, n in keys]
