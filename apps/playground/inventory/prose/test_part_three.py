"""Reconcile printed references, body locations and the independent review."""

import json
import os
import unittest
from pathlib import Path

from ledger import ReviewError, check_sources, pins
from part_three import match_headings, reconcile, review, toc_rows


class LocatorTests(unittest.TestCase):
    def test_toc_keeps_unambiguous_printed_and_physical_pages(self):
        rows = toc_rows(
            [
                "Foreword ........ v",
                "7.4 Required features ..... 10",
                "Annex A (informative) Outputs .......23",
            ]
        )
        self.assertEqual(
            [(r["ref"], r["folio"], r["page"]) for r in rows],
            [("Foreword", "v", 5), ("7.4", "10", 18), ("A", "23", 31)],
        )
        with self.assertRaises(ReviewError):
            toc_rows(["7.4 Title .... 10", "7.4 Duplicate .... 11"])

    def test_heading_wrapping_and_header_do_not_shift_the_body(self):
        refs = toc_rows(["9.4 Stage in two lines ........19"])
        page = [
            "9.4 Stage in two lines",
            "19",
            "previous material",
            "9.4 Stage",
            "in two lines",
        ]
        self.assertEqual(
            match_headings({"9.4": 27}, {27: page}, refs), {"9.4": (27, 4)}
        )
        for bad in [page[:-1], page + page, ["Header", "19", "9.4 Another heading"]]:
            with self.assertRaises(ReviewError):
                match_headings({"9.4": 27}, {27: bad}, refs)

    def test_an_article_and_detached_edition_number_are_not_headings(self):
        refs = toc_rows(
            ["Foreword ........ v", "5 Summary ..... 2", "Annex A Notes ..... 3"]
        )
        pages = {
            5: ["Foreword", "Foreword", "5", "th"],
            10: ["header", "2", "5 Summary", "A new word"],
            11: ["header", "3", "Annex A", "Notes"],
        }
        self.assertEqual(
            match_headings({"Foreword": 5, "5": 10, "A": 11}, pages, refs)["A"], (11, 3)
        )

    def test_unlisted_terms_must_also_exist_once(self):
        table = [{"ref": "3", "page": 11, "folio": "3", "title": "3 Vocabulary"}]
        page = ["header", "3", "3 Vocabulary", "3.1", "first", "3.2", "second"]
        self.assertEqual(
            match_headings({"3": 11, "3.1": 11, "3.2": 11}, {11: page}, table)["3.1"],
            (11, 4),
        )
        with self.assertRaises(ReviewError):
            match_headings({"3": 11, "3.1": 11, "3.2": 11}, {11: page[:-2]}, table)
        with self.assertRaises(ReviewError):
            match_headings({"3": 11, "3.1": 11}, {11: page}, table)

    def test_disagreeing_engines_or_missing_reviewer_rows_fail(self):
        expected = {"9.4": 27}
        first = {"9.4": (27, 9)}
        self.assertEqual(reconcile(expected, first, {"9.4": (27, 12)}), expected)
        for different in [{}, {"9.4": (28, 9)}, {"9.4": (27, 9), "A": (31, 2)}]:
            with self.assertRaises(ReviewError):
                reconcile(expected, first, different)

    @unittest.skipUnless(os.environ.get("DATTAM_XSD_DIR"), "ECMA archives unavailable")
    def test_every_printed_clause_and_each_defined_term(self):
        source = check_sources(Path(os.environ["DATTAM_XSD_DIR"]), pins())[2]
        result = review(source)
        rows = result["clauses"]
        self.assertEqual(len(rows), 48)
        self.assertEqual(len({r["id"] for r in rows}), 48)
        self.assertEqual(sum(r["listed"] for r in rows), 41)
        self.assertEqual(
            {
                r["ref"]: r["page"]
                for r in rows
                if r["ref"] in ("7.4", "9.4", "A.2.7", "B")
            },
            {"7.4": 18, "9.4": 27, "A.2.7": 39, "B": 41},
        )
        # Physical lines in the extractor include whitespace-only records.
        clause = next(row for row in rows if row["ref"] == "9.4")
        self.assertEqual((clause["pdfiumLine"], clause["pypdfLine"]), (17, 18))
        self.assertNotIn("title", json.dumps(result))
        self.assertNotIn("Attribute", json.dumps(result))
        self.assertEqual(review(source), result)
