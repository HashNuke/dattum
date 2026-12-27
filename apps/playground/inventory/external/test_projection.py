"""Small synthetic reference documents, independent of GRID and Dattum."""

import hashlib
import unittest
from io import BytesIO
from pathlib import Path
from tempfile import TemporaryDirectory
from zipfile import ZipFile

from projection import ProjectionError, prepare, project

NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
ROWS = """<row r="1">
 <c r="A1"><v>4</v></c>
 <c r="B1"><f t="shared" ref="B1:B2" si="4">A1+$C$1</f><v>7</v></c>
 <c r="C1" t="n"><v>3</v></c>
 <c r="D1"><f t="array" ref="D1:E1">SEQUENCE(1,2)</f><v>1</v></c>
 <c r="E1"><v>2</v></c>
 <c r="F1" t="str"><f>TEXT()</f><v>#N/A</v></c>
 <c r="G1" t="e"><f>NA()</f><v>#N/A</v></c>
 <c r="H1" t="b"><f>TRUE()</f><v>1</v></c>
 <c r="I1"><f>A1*2</f></c>
 </row>
 <row r="2">
 <c r="A2"><v>6</v></c>
 <c r="B2"><f t="shared" si="4"/><v>9</v></c>
 <c r="C2" t="s"><v>0</v></c>
 <c r="D2"/>
 <c r="E2" t="inlineStr"><is><t>A &amp; B</t></is></c>
 </row>"""


def book(rows=ROWS, workbook_extra="", extra_parts=()):
    stream = BytesIO()
    with ZipFile(stream, "w") as archive:
        archive.writestr(
            "xl/workbook.xml",
            f'<workbook xmlns="{NS}" xmlns:r="{REL}"><sheets><sheet name="Local" r:id="doc"/></sheets>{workbook_extra}</workbook>',
        )
        archive.writestr(
            "xl/_rels/workbook.xml.rels",
            f'<Relationships xmlns="{PKG}"><Relationship Id="doc" Type="{REL}/worksheet" Target="worksheets/other.xml"/></Relationships>',
        )
        archive.writestr(
            "xl/sharedStrings.xml",
            f'<sst xmlns="{NS}"><si><r><t>West</t></r><r><t> office</t></r></si></sst>',
        )
        archive.writestr(
            "xl/worksheets/other.xml",
            f'<worksheet xmlns="{NS}"><sheetData>{rows}</sheetData></worksheet>',
        )
        for name in extra_parts:
            archive.writestr(name, b"<extra/>")
        archive.writestr("unchanged", b"data")
    return stream.getvalue()


class ProjectionTests(unittest.TestCase):
    def test_unprojected_inputs_prevent_comparing_complete_cell_inputs(self):
        for extra, parts in [
            (
                '<definedNames><definedName name="tax">5</definedName></definedNames>',
                (),
            ),
            ("<externalReferences/>", ()),
            ('<calcPr iterate="1"/>', ()),
            ('<calcPr fullPrecision="0"/>', ()),
            ("", ("xl/tables/table1.xml",)),
            ("", ("xl/externalLinks/externalLink1.xml",)),
        ]:
            with self.subTest(extra=extra, parts=parts):
                result, _ = project(book(workbook_extra=extra, extra_parts=parts))
                self.assertTrue(result["unmodelled"])
        result, _ = project(book(workbook_extra='<calcPr calcId="44"/>'))
        self.assertFalse(result["unmodelled"])

    def test_typed_projection_and_whole_file_control(self):
        original, changed = project(book())
        view = original["sheets"][0]
        self.assertEqual(view["name"], "Local")
        self.assertEqual(view["arrays"], ["D1:E1"])
        self.assertEqual(view["followers"], ["E1"])
        cells = dict(view["cells"])
        self.assertEqual(cells["B1"], {"formula": "A1+$C$1", "cached": 7})
        self.assertEqual(cells["B2"], {"formula": "A2+$C$1", "cached": 9})
        self.assertEqual(cells["F1"]["cached"], "#N/A")
        self.assertEqual(cells["G1"]["cached"], {"error": "#N/A"})
        self.assertIs(cells["H1"]["cached"], True)
        self.assertNotIn("cached", cells["I1"])
        self.assertEqual(cells["C2"], "West office")
        self.assertEqual(cells["E2"], "A & B")
        self.assertNotIn("D2", cells)
        self.assertEqual(original["poisoned"], 7)
        other = project(changed)[0]
        after = dict(other["sheets"][0]["cells"])
        for key in ["B1", "B2", "D1", "F1", "G1", "H1"]:
            self.assertNotEqual(type(cells[key]["cached"]), type(after[key]["cached"]))
            self.assertEqual(cells[key]["formula"], after[key]["formula"])
        for key in ["C1", "C2", "I1", "E2"]:
            self.assertEqual(cells[key], after[key])
        self.assertIs(type(after["E1"]), bool)
        with ZipFile(BytesIO(changed)) as archive:
            self.assertEqual(archive.read("unchanged"), b"data")

    def test_missing_or_unexpected_owners_are_never_numbers(self):
        for rows in [
            ROWS.replace('si="4"/>', 'si="7"/>'),
            ROWS.replace('ref="B1:B2"', 'ref="B1:B1"'),
            ROWS.replace('r="C1"', 'r="A1"'),
            ROWS.replace('t="b"', 't="mystery"'),
            ROWS.replace("D1:E1", "D1:XFD1048576"),
        ]:
            with self.assertRaises(ProjectionError):
                project(book(rows))

    def test_source_pins_before_open_and_private_outputs(self):
        with TemporaryDirectory() as directory:
            root = Path(directory)
            path = root / "book.xlsx"
            path.write_bytes(book())
            request = {"path": str(path), "digest": "invalid"}
            with self.assertRaises(ProjectionError):
                prepare(request, root, 0)
            self.assertFalse((root / "0.json").exists())
            request["digest"] = hashlib.sha256(path.read_bytes()).hexdigest()
            digest = prepare(request, root, 0)
            self.assertEqual(
                digest, hashlib.sha256((root / "0.json").read_bytes()).hexdigest()
            )
            self.assertTrue((root / "0.json").is_file())
            self.assertTrue((root / "0.xlsx").is_file())

    def test_followers_with_recalculation_markers_are_outputs(self):
        rows = ROWS.replace('<c r="E1"><v>', '<c r="E1"><f ca="1"/><v>')
        view, changed = project(book(rows))
        self.assertEqual(dict(view["sheets"][0]["cells"])["E1"], 2)
        self.assertIs(dict(project(changed)[0]["sheets"][0]["cells"])["E1"], True)
        with self.assertRaises(ProjectionError):
            project(book(rows.replace('<f ca="1"/>', "<f>1</f>")))

    def test_whitespace_is_part_of_a_cached_string(self):
        rows = ROWS.replace("<v>#N/A</v>", '<v xml:space="preserve">  </v>', 1)
        view, changed = project(book(rows))
        self.assertEqual(dict(view["sheets"][0]["cells"])["F1"]["cached"], "  ")
        self.assertIs(
            dict(project(changed)[0]["sheets"][0]["cells"])["F1"]["cached"], True
        )

    def test_actual_shared_owner_may_differ_from_top_left(self):
        rows = ROWS.replace('ref="B1:B2"', 'ref="A1:B2"')
        view, _ = project(book(rows))
        self.assertEqual(dict(view["sheets"][0]["cells"])["B2"]["formula"], "A2+$C$1")
        with self.assertRaises(ProjectionError):
            project(book(rows.replace('ref="A1:B2"', 'ref="B2:B3"')))

    def test_formula_text_results_use_one_pass_spreadsheet_escapes(self):
        for xml, expected in [
            ("_x000A__x005F_x000D_", "\n_x000D_"),
            ("_x005f_x005F_", "_x005F_"),
            ("", ""),
        ]:
            original, _ = project(book(ROWS.replace("#N/A", xml, 1)))
            record = dict(original["sheets"][0]["cells"])["F1"]
            self.assertEqual(record["cached"], expected)
        original, _ = project(book(ROWS.replace("<v>#N/A</v>", "", 1)))
        self.assertNotIn("cached", dict(original["sheets"][0]["cells"])["F1"])

    def test_metadata_resolves_rich_errors_and_is_removed_from_changed_answers(self):
        rows = """<row r="1">
          <c r="A1" t="e" cm="2" vm="2"><f>1</f><v>#VALUE!</v></c>
          <c r="B1" t="e" vm="1"><f>2</f><v>#VALUE!</v></c>
          <c r="C1" t="e" vm="1"><v>#VALUE!</v></c>
          </row>"""
        rd = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
        stream = BytesIO(book(rows))
        with ZipFile(stream, "a") as archive:
            archive.writestr(
                "xl/metadata.xml",
                f"""<metadata xmlns="{NS}" xmlns:d="{rd}">
              <metadataTypes><metadataType name="XLDAPR"/><metadataType name="XLRICHVALUE"/></metadataTypes>
              <futureMetadata name="XLDAPR"/>
              <futureMetadata name="XLRICHVALUE"><bk><extLst><ext><d:rvb i="1"/></ext></extLst></bk>
              <bk><extLst><ext><d:rvb i="0"/></ext></extLst></bk></futureMetadata>
              <valueMetadata><bk><rc t="2" v="1"/></bk><bk><rc t="2" v="0"/></bk></valueMetadata></metadata>""",
            )
            archive.writestr(
                "xl/richData/rdrichvaluestructure.xml",
                f"""<rvStructures xmlns="{rd}">
              <s t="_error"><k n="errorType" t="i"/></s>
              <s t="_error"><k n="subType" t="i"/><k n="errorType" t="i"/></s></rvStructures>""",
            )
            archive.writestr(
                "xl/richData/rdrichvalue.xml",
                f"""<rvData xmlns="{rd}">
              <rv s="1"><v>0</v><v>13</v></rv><rv s="0"><v>8</v></rv></rvData>""",
            )
        view, changed = project(stream.getvalue())
        cells = dict(view["sheets"][0]["cells"])
        self.assertEqual(cells["A1"]["cached"], {"error": "#SPILL!"})
        self.assertEqual(cells["B1"]["cached"], {"error": "#CALC!"})
        self.assertEqual(cells["C1"], {"error": "#CALC!"})
        with ZipFile(BytesIO(changed)) as archive:
            xml = archive.read("xl/worksheets/other.xml")
            self.assertEqual(xml.count(b' vm="'), 1)
            self.assertIn(b' cm="2"', xml)
        self.assertEqual(
            dict(project(changed)[0]["sheets"][0]["cells"])["C1"], cells["C1"]
        )
        # Old fb fallbacks precede the indexed values in some structures.
        for code, error in [(4, "#NAME?"), (6, "#N/A"), (14, "#BUSY!")]:
            trial = BytesIO()
            with ZipFile(stream) as before, ZipFile(trial, "w") as after:
                for name in before.namelist():
                    source = before.read(name)
                    after.writestr(
                        name,
                        source.replace(
                            b"<v>8</v>", f"<fb>#VALUE!</fb><v>{code}</v>".encode()
                        ),
                    )
            alternative, _ = project(trial.getvalue())
            self.assertEqual(
                dict(alternative["sheets"][0]["cells"])["A1"]["cached"],
                {"error": error},
            )
