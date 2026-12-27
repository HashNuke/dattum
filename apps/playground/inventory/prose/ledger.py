# /// script
# requires-python = ">=3.11"
# dependencies = ["pypdf==7.4.2", "pypdfium2==5.16.1"]
# ///
"""Build a local page and supplement ledger for the four ECMA volumes.

No archive is opened before the pinned digests match. Page and outline
identifiers are independent of text extraction. Derived cues and coordinates
are only search aids. Do not copy source paragraphs into tracked output.
"""

import json
import re
import sys
from argparse import ArgumentParser
from dataclasses import dataclass
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from shutil import copyfileobj
from tempfile import TemporaryFile
from unicodedata import normalize
from urllib.parse import urlsplit
from zipfile import ZipFile

import pypdfium2 as pdfium
from pypdf import PdfReader

HERE = Path(__file__).parent
KEYWORDS = re.compile(
    r"\b(shall|must|should|may|required|prohibited|default)\b", re.IGNORECASE
)
NUMBER = re.compile(
    r"^(?:Annex\s+)?([0-9]+(?:\.[0-9]+)*|[A-Z](?:\.[0-9]+)*)(?:\.|\s|$)"
)


class ReviewError(ValueError):
    """Report source and extraction failures without echoing any source text."""


@dataclass(frozen=True)
class Volume:
    pin: dict
    data: bytes
    supplements: list[dict]

    @property
    def key(self):
        item = self.pin
        return f"ecma376-p{item['part']}:{item['sha256']}:{item['pdfSha256']}"


def pins():
    archives = json.loads((HERE.parent / "ecma.json").read_text(encoding="utf-8"))
    documents = json.loads((HERE / "pdf.json").read_text(encoding="utf-8"))
    if [v["part"] for v in archives] != [1, 2, 3, 4]:
        raise ReviewError("expected four volumes")
    for archive, document in zip(archives, documents, strict=True):
        if (
            archive["part"] != document["part"]
            or archive["sha256"] != document["archiveSha256"]
        ):
            raise ReviewError("PDF and schema sources differ")
    return [a | d for a, d in zip(archives, documents)]


def check_sources(directory, editions):
    """Check all four outer digests first and only then read their contents."""
    archives = {}
    for entry in editions:
        part = entry["part"]
        if part in archives:
            raise ReviewError("duplicate volume")
        path = directory / Path(urlsplit(entry["source"]).path).name
        if not path.is_file():
            raise ReviewError(f"part {part} missing")
        raw = path.read_bytes()
        if sha256(raw).hexdigest() != entry["sha256"]:
            raise ReviewError(f"part {part} archive digest mismatch")
        archives[part] = raw

    volumes = []
    for entry in editions:
        part = entry["part"]
        with ZipFile(BytesIO(archives[part])) as archive:
            members = archive.namelist()
            if (
                len(members) != len(set(members))
                or len(members) != entry["supplements"] + 1
                or entry["document"] not in members
            ):
                raise ReviewError(f"part {part} member mismatch")
            data = archive.read(entry["document"])
            if sha256(data).hexdigest() != entry["pdfSha256"]:
                raise ReviewError(f"part {part} PDF digest mismatch")
            extras = [
                {"file": name, "sha256": sha256(archive.read(name)).hexdigest()}
                for name in sorted(members)
                if name != entry["document"]
            ]
        volumes.append(Volume(entry, data, extras))
    return volumes


def page_count(data):
    """Use a PDF parser independent of the rendering and text engine."""
    return len(PdfReader(BytesIO(data)).pages)


def page_signal(text):
    """Summarize every page, even pages without searchable text or cue words."""
    lines = text.splitlines()
    cues = {}
    for offset, line in enumerate(lines, 1):
        for hit in KEYWORDS.finditer(normalize("NFKC", line).replace("\u00ad", "")):
            cues.setdefault(hit[1].lower(), []).append(offset)
    return {
        "characters": len(text),
        "lines": len(lines),
        "textSha256": sha256(text.encode("utf-8")).hexdigest(),
        "cues": cues,
    }


def outline_targets(document, volume):
    by_page = {}
    count = 0
    for count, item in enumerate(document.get_toc(max_depth=32), 1):
        dest = item.get_dest()
        page = dest.get_index() if dest else None
        if page is None or not 0 <= page < len(document):
            raise ReviewError(f"invalid outline target {count}")
        title = item.get_title()
        number = NUMBER.match(title.strip())
        by_page.setdefault(page + 1, []).append(
            {
                "id": f"{volume.key}:outline:{count}",
                "depth": item.level + 1,
                "number": number[1] if number else None,
                "titleSha256": sha256(title.encode()).hexdigest(),
            }
        )
    if count != volume.pin["outlines"]:
        raise ReviewError("outline count mismatch")
    return by_page


def page_records(volume):
    """Yield physical page locators, preserving all coincident bookmark targets."""
    with pdfium.PdfDocument(volume.data) as document:
        if len(document) != volume.pin["pages"] or page_count(volume.data) != len(
            document
        ):
            raise ReviewError("page count mismatch")
        targets = outline_targets(document, volume)
        for index in range(len(document)):
            number = index + 1
            page = document[index]
            try:
                content = page.get_textpage()
                text = content.get_text_bounded()
                content.close()
            finally:
                page.close()
            yield {
                "id": f"{volume.key}:page:{number}",
                "page": number,
                "outline": targets.get(number, []),
                **page_signal(text),
            }


def render(directory, output):
    for volume in check_sources(directory, pins()):
        meta = {
            key: volume.pin[key]
            for key in ("part", "document", "publication", "pages", "outlines")
        }
        meta.update(
            id=volume.key,
            supplements=volume.supplements,
            pdfium=str(pdfium.PDFIUM_INFO),
            binding=str(pdfium.PYPDFIUM_INFO),
        )
        output.write(json.dumps(meta, sort_keys=True) + "\n")
        for record in page_records(volume):
            output.write(json.dumps(record, sort_keys=True) + "\n")


def main():
    parser = ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    parser.add_argument(
        "--check", action="store_true", help="validate without emitting JSON Lines"
    )
    options = parser.parse_args()
    # Do not publish a partial report if a late source or page fails.
    with TemporaryFile(mode="w+", encoding="utf-8") as output:
        render(options.directory, output)
        if not options.check:
            output.seek(0)
            copyfileobj(output, sys.stdout)


if __name__ == "__main__":
    try:
        main()
    except ReviewError as error:
        sys.exit(str(error))
    except Exception as error:  # noqa: BLE001 - prevent parser messages leaking excerpts
        sys.exit(f"extraction failed ({type(error).__name__})")
