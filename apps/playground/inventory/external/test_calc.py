"""Small independent controls for the optional external Calc route."""

import math
import os
import unittest
import xml.etree.ElementTree as ET

from calc import build, evaluate
from flat import FlatError, T


def pair(left, right, rule="equal", digits=None):
    return {"rule": rule, "left": left, "right": right, "digits": digits}


class CalcTests(unittest.TestCase):
    def test_omit_unrepresentable_text_before_writing_xml(self):
        for text in ["\ud800", "\udfff", "x\uffff", "\x01"]:
            with self.assertRaises(FlatError):
                build([pair(text, "plain")])

    def test_only_fixed_expressions_are_executable(self):
        value = "=1+2 & <>"
        raw = build(
            [
                pair(value, value),
                pair(12, 13, "round", 2),
                pair(12, 13, "significant", 12),
            ]
        )
        cells = list(ET.fromstring(raw).iter(T + "table-cell"))
        formulas = [x.get(T + "formula") for x in cells if T + "formula" in x.attrib]
        self.assertEqual(len(formulas), 3)
        self.assertNotIn(value, "".join(formulas))
        self.assertEqual(formulas[0], "of:=[.A1]=[.B1]")
        self.assertIn("ROUND([.A2];2)", formulas[1])
        self.assertIn("ROUNDSIG([.A3];12)", formulas[2])
        for bad in (
            pair("3", 3),
            pair(True, 1),
            pair("", ""),
            pair(1, 2, "bad"),
            pair(1, 2, "round", 0),
            pair(1, 2, "round", True),
            pair(math.inf, 0),
        ):
            with self.assertRaises(FlatError):
                build([bad])

    @unittest.skipUnless(
        os.getenv("DATTAM_SOFFICE"), "optional external Calc reference"
    )
    def test_native_rounding_and_equality(self):
        probes = [
            pair(1, 1),
            pair(1, 2),
            pair("Hello", "hello"),
            pair("=2+2", "4"),
            pair("=2+2", "=2+2"),
            pair("x & <", "x & <"),
            pair(0.1 + 0.2, 0.3),
            pair(1.25, 1.3, "round", 1),
            pair(-1.25, -1.3, "round", 1),
            pair(1.23, 1.24, "significant", 2),
            pair(1.23, 1.24, "significant", 3),
        ]
        version, values = evaluate(probes)
        self.assertRegex(version, r"^\d+\.\d+\.\d+")
        self.assertEqual(
            values,
            [True, False, True, False, True, True, True, True, True, True, False],
        )
        matrix = [
            pair(x, x, kind, digits)
            for kind in ("round", "significant")
            for digits in range(1, 16)
            for x in (
                0,
                1e-20,
                1e20,
                1.25,
                -1.25,
                math.nextafter(1.25, 1),
                math.nextafter(1.25, 2),
            )
        ]
        self.assertTrue(all(evaluate(matrix)[1]))


class BridgeTests(unittest.TestCase):
    def test_digest_covers_accepted_original_and_its_private_projection(self):
        import hashlib
        import json
        from pathlib import Path
        from tempfile import TemporaryDirectory

        from flat_cli import prepare
        from test_flat import doc, row

        with TemporaryDirectory() as root:
            folder = Path(root)
            data = doc(row())
            path = folder / "test.fods"
            path.write_bytes(data)
            request = {
                "path": str(path),
                "digest": hashlib.sha256(data).hexdigest(),
                "addresses": [["Local", "A1"]],
            }
            checksum = prepare(request, folder, 0)
            private = (folder / "0.flat.json").read_bytes()
            self.assertEqual(checksum, hashlib.sha256(private).hexdigest())
            self.assertEqual(
                json.loads(private),
                {
                    "inputDigest": request["digest"],
                    "answers": [{"role": "literal", "rule": "equal", "value": 2}],
                },
            )
            path.write_bytes(doc(row('office:value-type="float" office:value="12"')))
            with self.assertRaises(FlatError):
                prepare(request, folder, 1)
