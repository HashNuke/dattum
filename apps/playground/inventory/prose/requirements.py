# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf==7.4.2", "pypdfium2==5.16.1"]
# ///
"""Map reviewed Part 3 decisions to the pinned PDF without redistributing it.

Run with a local four-archive directory. Printed page references are physical,
one-based. Rule identity is the source key, start page, clause and reviewed
occurrence. Line and half-open character offsets are PDFium search aids only.
"""

import json
import re
import sys
from hashlib import sha256
from pathlib import Path
from unicodedata import normalize

from ledger import HERE, ReviewError, check_sources, pins
from part_three import pdfium_text, review

MARKER = re.compile(
    r"\[(example|note|guidance|rationale):|end (example|note|guidance|rationale)\.?\]",
    re.IGNORECASE,
)
CUE = re.compile(
    r"\b(shall|should|must|may|required|prohibited|default|except|unless|only|optional|if|either|instead|when|constraints?|cannot|otherwise)\b",
    re.IGNORECASE,
)
LINK = re.compile(r"§\s*(\d+(?:\.\d+)*)")
NORMATIVE = {"1", "2", "3", "4", "7", "8", "9"}


# Independently reviewed occurrence list, ordered by permanent key, so lost
# rows are detectable even where several constraints occupy the same lines.
ROSTER = [
    "1",
    "2",
    "2",
    "3.1",
    "3.2",
    "3.3",
    "3.4",
    "3.5",
    "3.6",
    "3.7",
    "4",
    "7.1",
    "7.1",
    "7.1",
    "7.2",
    "7.2",
    "7.3",
    "7.3",
    "7.3",
    "7.4",
    "7.4",
    "7.5",
    "7.5",
    "7.5",
    "7.6",
    "7.6",
    "7.6",
    "7.7",
    "7.7",
    "8",
    "8",
    "9.1",
    "9.1",
    "9.1",
    "9.1",
    "9.1",
    "9.1",
    "9.2",
    "9.2",
    "9.2",
    "9.2",
    "9.3",
    "9.3",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.4",
    "9.1",
]


def fragments(lines):
    """Preserve text before and after embedded examples as separate spans."""
    active = None
    sequence = 0

    def span(start, end):
        text = normalize("NFKC", line[start:end]).replace("\u00ad", "")
        return {
            "line": number,
            "start": start,
            "end": end,
            "kind": active or "body",
            "block": sequence if active else None,
            "links": LINK.findall(text),
            "cues": [s.lower() for s in CUE.findall(text)],
        }

    for number, line in enumerate(lines, 1):
        start = 0
        for match in MARKER.finditer(line):
            if match[1]:
                if active:
                    raise ReviewError("nested explanatory block")
                if match.start() > start:
                    yield span(start, match.start())
                start = match.start()
                sequence += 1
                active = match[1].lower()
            else:
                if active != match[2].lower():
                    raise ReviewError("unbalanced explanatory block")
                yield span(start, match.end())
                start = match.end()
                active = None
        if start < len(line) or not line:
            yield span(start, len(line))
    if active:
        raise ReviewError("unfinished explanatory block")


def inspect_rules(data, refs):
    """Validate identities and the review-only status before any joins."""
    clauses = data["clauses"]
    if set(clauses) != refs:
        raise ReviewError("missing or unexpected clause")
    for ref, clause in clauses.items():
        kind = "normative" if ref.split(".")[0] in NORMATIVE else "informative"
        if clause["kind"] != kind or not clause["topic"].strip():
            raise ReviewError("invalid scope")
    keys = set()
    for r in data["rules"]:
        key = r["key"]
        if not re.fullmatch("MCE-[0-9]{3}", key) or key in keys:
            raise ReviewError("duplicate or invalid occurrence")
        keys.add(key)
        if r["ref"] not in refs or clauses[r["ref"]]["kind"] != "normative":
            raise ReviewError("unknown or informative assignment")
        if r["role"] not in {"profile", "producer", "reader", "review"} or r[
            "kind"
        ] not in {"syntax", "processing", "advice", "context"}:
            raise ReviewError("invalid role")
        if r["status"] != "deferred" or r["stage"] not in {
            "A1b",
            "B2a",
            "B2b",
            "B2c",
            "B2d",
        }:
            raise ReviewError("missing checkpoint or premature evidence")
        if not all(r[k].strip() for k in ("summary", "positive", "negative")):
            raise ReviewError("missing case")
        for point in (r["from"], r["to"]):
            if len(point) != 2 or not all(type(v) is int and v > 0 for v in point):
                raise ReviewError("invalid source coordinates")
        if r["from"] > r["to"]:
            raise ReviewError("reversed span")
    if {r["key"]: r["ref"] for r in data["rules"]} != {
        f"MCE-{i:03d}": ref for i, ref in enumerate(ROSTER, 1)
    }:
        raise ReviewError("changed occurrence roster")


def report(source, data):
    """Index every physical line including running matter and uncued text."""
    if source.pin["pdfSha256"] != data["pdfSha256"]:
        raise ReviewError("different source")
    clauses = review(source)["clauses"]
    inspect_rules(data, {c["ref"] for c in clauses})
    for clause in clauses:
        if data["clauses"][clause["ref"]]["page"] != clause["page"]:
            raise ReviewError("clause page drift")
    headings = {(c["page"], c["pdfiumLine"]): c["ref"] for c in clauses}
    extracted = list(pdfium_text(source.data))
    if sha256("\f".join(extracted).encode()).hexdigest() != data["textSha256"]:
        raise ReviewError("extraction drift")
    pages = []
    coordinates = []
    raw = []
    for number, text in enumerate(extracted, 1):
        lines = text.splitlines()
        pages.append({"page": number, "lines": len(lines), "spans": []})
        for i, line in enumerate(lines, 1):
            coordinates.append((number, i))
            raw.append(line)
    rules = []
    endpoints = set(coordinates)
    for r in data["rules"]:
        if tuple(r["from"]) not in endpoints or tuple(r["to"]) not in endpoints:
            raise ReviewError("unmapped endpoint")
        # A reviewer may refine coordinates without changing this identity.
        key = (
            f"{source.key}:page:{r['from'][0]}:clause:{r['ref']}:occurrence:{r['key']}"
        )
        rules.append({**r, "id": key})
    ref = None
    matched = set()
    anchors = {}
    for segment in fragments(raw):
        index = segment["line"] - 1
        page, line = coordinates[index]
        if (page, line) in headings:
            ref = headings[page, line]
        kind = segment["kind"]
        if (
            (page >= 9 and line <= 2)
            or (page == 5 and line == 1)
            or (page == 6 and line <= 2)
        ):
            kind = "running"
        elif page <= 4 or page in (7, 8):
            kind = "front"
        elif (page, line) in headings or (page, line) in {(24, 4), (27, 18)}:
            kind = "heading"
        elif ref and data["clauses"][ref]["kind"] == "informative":
            kind = "informative"
        elif (page, line) == (11, 4):
            kind = "scope"  # introduces the seven definitions
        running = kind in {"front", "running"}
        keys = []
        if kind == "body":
            anchors[page, line] = ref
            for rule in rules:
                if rule["from"] <= [page, line] <= rule["to"]:
                    if rule["ref"] != ref:
                        raise ReviewError("rule crosses clause boundary")
                    keys.append(rule["key"])
                    matched.add(rule["key"])
            if (
                not keys
                and 9 <= page <= 30
                and raw[index][segment["start"] : segment["end"]].strip()
            ):
                raise ReviewError(
                    f"unassigned processing text on page {page}, line {line}"
                )
        pages[page - 1]["spans"].append(
            {
                **segment,
                "line": line,
                "kind": kind,
                "ref": None if running else ref,
                "block": None if running else segment["block"],
                "rules": keys,
                "id": f"{source.key}:page:{page}:pdfium:{line}:{segment['start']}",
            }
        )
    for rule in rules:
        if any(
            anchors.get(tuple(rule[edge])) != rule["ref"] for edge in ("from", "to")
        ):
            raise ReviewError("invalid rule endpoint")
    if {r["key"] for r in rules} != matched:
        raise ReviewError("rule does not reach body text")
    return {
        "pdfSha256": data["pdfSha256"],
        "textSha256": data["textSha256"],
        "pages": pages,
        "clauses": clauses,
        "rules": rules,
    }


if __name__ == "__main__":
    if len(sys.argv) != 2:
        sys.exit("Supply the local ECMA archive directory")
    try:
        volume = check_sources(Path(sys.argv[1]), pins())[2]
        data = json.loads((HERE / "review.json").read_text(encoding="utf-8"))
        print(json.dumps(report(volume, data), sort_keys=True))
    except ReviewError as error:
        sys.exit(str(error))
    except Exception as error:  # noqa: BLE001 - conceal any source text in parser messages
        sys.exit(f"extraction failed ({type(error).__name__})")
