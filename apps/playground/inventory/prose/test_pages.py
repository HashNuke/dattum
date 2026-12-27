"""Small synthetic volumes verify the scanner without distributing standards."""

import json
import unittest
from hashlib import sha256
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from unittest.mock import patch
from zipfile import ZipFile

from ledger import ReviewError, check_sources, page_records, page_signal
from pypdf import PdfWriter


class PageLedgerTests(unittest.TestCase):
    def setUp(self):
        temporary = TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.root = Path(temporary.name)
        writer = PdfWriter()
        writer.add_blank_page(80, 90)
        writer.add_blank_page(80, 90)
        writer.add_outline_item(title="2.7.4 Confidential specimen", page_number=0)
        writer.add_outline_item(title="2.7.4 Another specimen", page_number=1)
        pdf = BytesIO()
        writer.write(pdf)
        path = self.root / "volume.zip"
        with ZipFile(path, "w") as archive:
            archive.writestr("review.pdf", pdf.getvalue())
            archive.writestr("attachment.zip", b"fixture")
        self.pin = {
            "part": 3,
            "source": "https://example.invalid/volume.zip",
            "sha256": sha256(path.read_bytes()).hexdigest(),
            "document": "review.pdf",
            "pdfSha256": sha256(pdf.getvalue()).hexdigest(),
            "pages": 2,
            "outlines": 2,
            "supplements": 1,
        }

    def source(self, **change):
        return check_sources(self.root, [{**self.pin, **change}])[0]

    def test_validate_every_archive_before_opening_any(self):
        bad = {**self.pin, "part": 4, "sha256": "0" * 64}
        with patch("ledger.ZipFile") as reader:
            with self.assertRaisesRegex(ReviewError, "digest"):
                check_sources(self.root, [self.pin, bad])
            reader.assert_not_called()

    def test_missing_drift_and_duplicate_parts_are_errors(self):
        for changed in [
            {"source": "https://example.invalid/missing.zip"},
            {"document": "absent.pdf"},
            {"pdfSha256": "0" * 64},
            {"supplements": 0},
        ]:
            with self.subTest(changed=changed), self.assertRaises(ReviewError):
                self.source(**changed)
        with self.assertRaisesRegex(ReviewError, "duplicate"):
            check_sources(self.root, [self.pin, self.pin])

    def test_physical_pages_and_supplements_are_all_addressable(self):
        source = self.source()
        one = list(page_records(source))
        self.assertEqual(one, list(page_records(source)))
        self.assertEqual([x["page"] for x in one], [1, 2])
        self.assertEqual([x["characters"] for x in one], [0, 0])
        self.assertNotEqual(one[0]["id"], one[1]["id"])
        self.assertEqual(one[0]["outline"][0]["number"], "2.7.4")
        self.assertNotEqual(one[0]["outline"][0]["id"], one[1]["outline"][0]["id"])
        self.assertNotIn("specimen", json.dumps(one))
        self.assertEqual(
            source.supplements[0]["sha256"], sha256(b"fixture").hexdigest()
        )

    def test_page_and_outline_counts_are_not_advisory(self):
        for change in [{"pages": 3}, {"outlines": 1}]:
            with self.subTest(change=change), self.assertRaises(ReviewError):
                list(page_records(self.source(**change)))
        with (
            patch("ledger.page_count", return_value=3),
            self.assertRaisesRegex(ReviewError, "page"),
        ):
            list(page_records(self.source()))

    def test_scope_and_tool_coordinates_are_separate(self):
        data = "An oﬃce must retain its data.\r\nAn office must retain its data.\r\nUnclassified material"
        first = page_signal(data)
        self.assertEqual(first["lines"], 3)
        self.assertEqual(first["cues"]["must"], [1, 2])
        self.assertNotIn("office", json.dumps(first))
        self.assertNotIn("requirement", first)
        self.assertEqual(page_signal("It sh\u00adall pass")["cues"], {"shall": [1]})
        self.assertNotIn("may", page_signal("maybe")["cues"])
