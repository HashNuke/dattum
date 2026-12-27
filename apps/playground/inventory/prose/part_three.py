# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf==7.4.2", "pypdfium2==5.16.1"]
# ///
"""Reconcile the 2015 Part 3 contents, page folios and manual locations.

Both PDF engines must find the same references in order. Their physical text
coordinates can differ. This is intentionally specific to this source digest.
"""

import json
import re
import sys
from io import BytesIO
from pathlib import Path

import pypdfium2 as pdfium
from ledger import HERE, ReviewError, check_sources, pins
from pypdf import PdfReader

FRONT = {"v": 5, "vi": 6}
TERM = re.compile(r"3\.[1-7]")
REFERENCE = re.compile(
    r"(?:[1-9](?:\.[1-9]\d*)*|[A-B](?:\.[1-9]\d*)*|Foreword|Introduction|Bibliography)"
)


def toc_rows(lines):
    """Split only on the leader, retaining title and printed folio for matching."""
    rows = []
    seen = set()
    for line in lines:
        cells = re.split(r"\.{3,}", line)
        if len(cells) != 2:
            raise ReviewError("unrecognized contents entry")
        title, folio = [cell.strip() for cell in cells]
        ref = title.removeprefix("Annex ").partition(" ")[0]
        if ref in seen or not REFERENCE.fullmatch(ref):
            raise ReviewError("invalid or duplicate contents reference")
        if folio in FRONT:
            physical = FRONT[folio]
        elif folio.isdecimal() and 1 <= int(folio) <= 35:
            physical = 8 + int(folio)
        else:
            raise ReviewError("unrecognized printed folio")
        seen.add(ref)
        rows.append({"ref": ref, "title": title, "folio": folio, "page": physical})
    return rows


def match_headings(expected, pages, contents):
    """Recognize wrapped headings in the body after the running header and folio."""
    listed = {item["ref"]: item for item in contents}
    if list(listed) != [key for key in expected if not TERM.fullmatch(key)]:
        raise ReviewError("contents differ from the manual list")
    result = {}
    for number, lines in pages.items():
        skip = 1 if number == 5 else 2
        if number >= 9 and (len(lines) < 2 or lines[1] != str(number - 8)):
            raise ReviewError(f"folio mismatch on page {number}")
        for offset in range(skip, len(lines)):
            line = lines[offset]
            ref = line.removeprefix("Annex ").partition(" ")[0]
            # The foreword splits its edition ordinal across lines. An article
            # at the start of a sentence does not introduce an annex.
            if (number == 5 and line == "5") or (
                ref in ("A", "B") and not line.startswith("Annex ")
            ):
                continue
            if not REFERENCE.fullmatch(ref):
                continue
            if ref not in expected or ref in result:
                raise ReviewError(f"unexpected heading on page {number}")
            if ref in listed:
                item = listed[ref]
                joined = " ".join(lines[offset : offset + 4])
                if item["page"] != number or not (joined + " ").startswith(
                    item["title"] + " "
                ):
                    raise ReviewError(f"heading mismatch on page {number}")
            elif not TERM.fullmatch(line):
                raise ReviewError(f"unknown definition on page {number}")
            result[ref] = (number, offset + 1)
    if list(result) != list(expected):
        raise ReviewError("missing or reordered heading")
    return result


def reconcile(expected, *observations):
    """Compare reference order and page assignments independently of line wraps."""
    for located in observations:
        if [(ref, value[0]) for ref, value in located.items()] != list(
            expected.items()
        ):
            raise ReviewError("conflicting physical locations")
    return expected


def locate(expected, text):
    # Unify wrapping and whitespace for comparison, then publish genuine
    # one-based locations in each engine's unmodified splitlines() output.
    pages, raw = {}, {}
    for number, page in enumerate(text, 1):
        raw[number] = [
            (n, s.strip()) for n, s in enumerate(page.splitlines(), 1) if s.strip()
        ]
        pages[number] = [s for _, s in raw[number]]
    contents = toc_rows(pages[3][3:] + pages[4][2:])
    body = {n: lines for n, lines in pages.items() if n in (5, 6) or n >= 9}
    matched = match_headings(expected, body, contents)
    return {
        ref: (page, raw[page][line - 1][0]) for ref, (page, line) in matched.items()
    }, contents


def pdfium_text(data):
    with pdfium.PdfDocument(data) as document:
        for index in range(len(document)):
            page = document[index]
            text = page.get_textpage()
            try:
                yield text.get_text_bounded()
            finally:
                text.close()
                page.close()


def review(source):
    metadata = json.loads((HERE / "part-three.json").read_text(encoding="utf-8"))
    if source.pin["pdfSha256"] != metadata["pdfSha256"]:
        raise ReviewError("different source, manual remap needed")
    expected = dict(metadata["locations"])
    if len(expected) != len(metadata["locations"]):
        raise ReviewError("duplicate manual reference")
    first, table = locate(expected, pdfium_text(source.data))
    reader = PdfReader(BytesIO(source.data))
    second, other = locate(expected, (page.extract_text() for page in reader.pages))
    reconcile(expected, first, second)
    if table != other:
        raise ReviewError("contents differ across extractors")
    folios = {item["ref"]: item["folio"] for item in table}
    return {
        "pdfSha256": metadata["pdfSha256"],
        "clauses": [
            {
                "id": f"{source.key}:page:{page}:clause:{ref}",
                "ref": ref,
                "page": page,
                "listed": ref in folios,
                "folio": folios.get(ref, str(page - 8)),
                "pdfiumLine": first[ref][1],
                "pypdfLine": second[ref][1],
            }
            for ref, page in expected.items()
        ],
    }


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Supply the local ECMA archive directory")
    try:
        volume = check_sources(Path(sys.argv[1]), pins())[2]
        print(json.dumps(review(volume), sort_keys=True))
    except ReviewError as error:
        sys.exit(str(error))
    except Exception as error:  # noqa: BLE001 - conceal any source text in parser messages
        sys.exit(f"extraction failed ({type(error).__name__})")
