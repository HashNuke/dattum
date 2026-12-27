"""A reviewed occurrence needs a stable source and an explicit verification gap."""

import copy
import json
import os
import unittest
from pathlib import Path

from ledger import HERE, ReviewError, check_sources, pins
from requirements import fragments, inspect_rules, report


class SpanTests(unittest.TestCase):
    def test_explicit_and_unclassified_text_both_survive_without_exporting_it(self):
        chunks = list(
            fragments(
                [
                    "A neutral sentence. [Example: shall remain illustrative",
                    "and optional. end example] Except for §2.3, the default is blank.",
                    "A new condition follows.",
                ]
            )
        )
        self.assertEqual(
            [(i["line"], i["kind"]) for i in chunks],
            [(1, "body"), (1, "example"), (2, "example"), (2, "body"), (3, "body")],
        )
        self.assertEqual(chunks[0]["cues"], [])
        self.assertEqual(chunks[1]["cues"], ["shall"])
        self.assertEqual(chunks[3]["cues"], ["except", "default"])
        self.assertEqual(chunks[3]["links"], ["2.3"])
        self.assertNotIn("neutral", json.dumps(chunks))
        self.assertNotIn("illustrative", json.dumps(chunks))
        self.assertEqual(chunks[0]["end"], chunks[1]["start"])

    def test_incomplete_or_unbalanced_blocks_fail_closed(self):
        for text in (
            "[Note: Unfinished",
            "end example]",
            "[Example: text end guidance]",
            "[Note: [Example: incomplete",
        ):
            with self.assertRaises(ReviewError):
                list(fragments([text]))

    def test_invalid_assignments_cannot_confer_coverage(self):
        review = json.loads((HERE / "review.json").read_text())
        refs = {
            ref
            for ref, _ in json.loads((HERE / "part-three.json").read_text())[
                "locations"
            ]
        }
        inspect_rules(review, refs)
        for i in range(len(review["rules"])):
            changed = copy.deepcopy(review)
            del changed["rules"][i]
            with self.subTest(dropped=i), self.assertRaises(ReviewError):
                inspect_rules(changed, refs)
        for key, value in [
            ("key", review["rules"][1]["key"]),
            ("ref", "18.7"),
            ("positive", " "),
            ("negative", ""),
            ("status", "verified"),
            ("stage", ""),
            ("role", "unreviewed"),
            ("from", [0, 1]),
            ("to", [1, 0]),
        ]:
            changed = copy.deepcopy(review)
            changed["rules"][0][key] = value
            with self.subTest(key=key), self.assertRaises(ReviewError):
                inspect_rules(changed, refs)
        review["clauses"]["9.4"]["kind"] = "informative"
        with self.assertRaises(ReviewError):
            inspect_rules(review, refs)

    @unittest.skipUnless(os.environ.get("DATTAM_XSD_DIR"), "Local archives unavailable")
    def test_part_three_all_lines_anchored_and_no_rule_implicitly_verified(self):
        source = check_sources(Path(os.environ["DATTAM_XSD_DIR"]), pins())[2]
        catalog = json.loads((HERE / "review.json").read_text(encoding="utf-8"))
        result = report(source, catalog)
        self.assertEqual(result, report(source, catalog))
        self.assertEqual(len(result["pages"]), 43)
        self.assertEqual(len(result["clauses"]), 48)
        self.assertTrue(all(item["status"] == "deferred" for item in result["rules"]))
        with self.subTest("complete roster"):
            self.assertEqual(len(result["rules"]), 55)
            self.assertTrue(
                any(
                    "ordinary" in rule["summary"]
                    and "MustUnderstand" in rule["summary"]
                    for rule in result["rules"]
                    if rule["ref"] == "9.1"
                )
            )
        with self.subTest("running text"):
            for p in result["pages"]:
                for s in p["spans"]:
                    if s["kind"] in {"running", "front"}:
                        self.assertIsNone(s["ref"])
                        self.assertIsNone(s["block"])
                    if s["kind"] == "body":
                        self.assertTrue(s["rules"])
            self.assertEqual(result["pages"][10]["spans"][3]["kind"], "scope")
        for alteration in ({"from": [13, 3]}, {"to": [16, 8]}, {"from": [16, 4]}):
            changed = copy.deepcopy(catalog)
            changed["rules"][11].update(alteration)
            with self.subTest(alteration=alteration), self.assertRaises(ReviewError):
                report(source, changed)

        self.assertIn("9.4", {item["ref"] for item in result["rules"]})
        ids = [span["id"] for page in result["pages"] for span in page["spans"]]
        self.assertEqual(len(ids), len(set(ids)))
        self.assertEqual(
            sum(p["lines"] for p in result["pages"]),
            sum(len({s["line"] for s in p["spans"]}) for p in result["pages"]),
        )
        active = [
            s
            for p in result["pages"]
            for s in p["spans"]
            if s["kind"] == "body" and s["rules"]
        ]
        self.assertEqual(
            {key for s in active for key in s["rules"]},
            {r["key"] for r in result["rules"]},
        )
        self.assertFalse(
            any(
                s["rules"]
                for p in result["pages"]
                for s in p["spans"]
                if s["kind"] != "body"
            )
        )
        self.assertNotIn("this part of ecma", json.dumps(result).lower())
        self.assertNotIn("example.com", json.dumps(result))
        self.assertTrue(all(source.pin["pdfSha256"] in s for s in ids))
        self.assertEqual(
            len(
                {
                    s["block"]
                    for p in result["pages"]
                    for s in p["spans"]
                    if s["kind"] == "example"
                }
            ),
            16,
        )
        for key in ("pdfSha256", "textSha256"):
            changed = copy.deepcopy(catalog)
            changed[key] = "0" * 64
            with self.subTest(field=key), self.assertRaises(ReviewError):
                report(source, changed)
        for change in ({"ref": "7.7"}, {"from": [16, 19], "to": [16, 20]}):
            changed = copy.deepcopy(catalog)
            changed["rules"][0].update(change)
            with self.subTest(change=change), self.assertRaises(ReviewError):
                report(source, changed)
