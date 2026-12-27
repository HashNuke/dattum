"""Original, minimal FODS test rows for the upstream assertion adapter."""

import unittest

from flat import FlatError, extract

NS = "urn:oasis:names:tc:opendocument:xmlns:"


def doc(rows, settings=""):
    return f"""<office:document xmlns:office="{NS}office:1.0" xmlns:table="{NS}table:1.0" xmlns:text="{NS}text:1.0" xmlns:of="{NS}of:1.2" office:version="1.4">
    <office:body><office:spreadsheet>{settings}<table:table table:name="Local">{rows}</table:table></office:spreadsheet></office:body></office:document>""".encode()


def row(
    value='office:value-type="float" office:value="2"',
    comparator="[.A1]=[.B1]",
    expected="",
    extra="",
    first="",
    last="",
):
    return f"""<table:table-row {extra}>
     <table:table-cell table:formula="of:=1+1" office:value-type="float" office:value="997" {first}/>
     <table:table-cell {value}>{expected}</table:table-cell>
     <table:table-cell table:formula="of:={comparator}" office:value-type="boolean" office:boolean-value="false" {last}/>
    </table:table-row>"""


def project(rows, number=1, sheet="Local", settings=""):
    return extract(doc(rows, settings), [(sheet, "A" + str(number))])[0]


class FlatTests(unittest.TestCase):
    def test_exact_identity_and_no_cached_answers(self):
        expected = {"role": "literal", "rule": "equal", "value": 2}
        self.assertEqual(project(row()), expected)
        changed = row().replace("997", "0").replace('"false"', '"true"')
        self.assertEqual(project(changed), expected)
        self.assertEqual(
            project(row('office:value-type="percentage" office:value="0.125"'))[
                "value"
            ],
            0.125,
        )
        self.assertIs(
            project(row('office:value-type="boolean" office:boolean-value="true"'))[
                "value"
            ],
            True,
        )
        self.assertEqual(
            project(row('office:value-type="float" office:value="3"'))["value"], 3
        )
        self.assertEqual(project(row(), sheet="Other"), {"role": "coordinate"})
        self.assertEqual(
            project(
                row().replace('xmlns:of="', 'xmlns:abc="').replace("of:=", "abc:=")
            ),
            {"role": "language"},
        )
        self.assertEqual(
            project(
                row().replace(
                    'table:formula="of:=1+1"',
                    'xmlns:of="urn:other" table:formula="of:=1+1"',
                )
            ),
            {"role": "language"},
        )
        self.assertEqual(
            project(
                row()
                .replace("of:=", "local:=")
                .replace(
                    "<table:table-row ", f'<table:table-row xmlns:local="{NS}of:1.2" '
                )
            ),
            expected,
        )

    def test_only_exact_same_row_comparisons(self):
        for syntax in ("([.B1]=[.A1])", "[$Local.A1]=[$Local.B1]", "[.A$1]=[.$B1]"):
            self.assertEqual(project(row(comparator=syntax))["rule"], "equal")
        for syntax in (
            "[.A1]=[.B2]",
            "[Other.A1]=[.B1]",
            "AND([.K1:.L1])",
            "ROUND([.A1];2)=ROUND([.B1];1)",
            "ISNA([.A1])",
            "ISERROR([.A2])",
            "IF(ISERROR([.A1]);1;0)",
            "[.A1]=[.A1]",
        ):
            self.assertEqual(project(row(comparator=syntax))["role"], "helper")
        for function, rule in [
            ("ROUND", "round"),
            ("ORG.LIBREOFFICE.ROUNDSIG", "significant"),
        ]:
            self.assertEqual(
                project(row(comparator=f"{function}([.A1];12)={function}([.B1];12)")),
                {"role": "literal", "rule": rule, "digits": 12, "value": 2},
            )
        self.assertEqual(
            project(row('table:formula="of:=3"', comparator="ISERROR([.A1])")),
            {"role": "predicate", "rule": "iserror"},
        )
        self.assertEqual(
            project(row().replace('table:formula="of:=[.A1]=[.B1]"', "")),
            {"role": "no-check"},
        )

    def test_no_assumptions_about_expected_cells(self):
        for value, role in [
            ('table:formula="of:=TRUE()"', "constant"),
            ('table:formula="of:=#N/A"', "constant"),
            ('table:formula="of:=2+2"', "computed"),
            ('office:value-type="date" office:date-value="2026-03-01"', "date"),
            ('office:value-type="time" office:time-value="PT2H"', "time"),
            ('office:value-type="currency" office:value="4"', "currency"),
            ("", "missing"),
            ('office:value-type="float" office:value="Infinity"', "value"),
        ]:
            self.assertEqual(project(row(value)), {"role": role})
        text = '<text:p>#N/A<text:s text:c="3"/><text:span>X</text:span><text:tab/>Y<text:line-break/>Z</text:p><text:p>next</text:p><office:annotation><text:p>ignore</text:p></office:annotation>'
        self.assertEqual(
            project(row('office:value-type="string"', expected=text))["value"],
            "#N/A   X\tY\nZ\nnext",
        )
        self.assertEqual(
            project(
                row(
                    'office:value-type="string"',
                    expected="<text:p><text:a>X</text:a></text:p>",
                )
            )["role"],
            "value",
        )
        self.assertEqual(
            project(
                row(),
                settings='<table:calculation-settings table:precision-as-shown="true"/>',
            )["role"],
            "settings",
        )

    def test_sparse_repetition_groups_and_array_membership(self):
        padding = '<table:table-row table:number-rows-repeated="900000"><table:table-cell table:number-columns-repeated="1024"/></table:table-row>'
        item = row(comparator="[.A900001]=[.B900001]")
        self.assertEqual(
            project(
                "<table:table-row-group>" + padding + item + "</table:table-row-group>",
                900001,
            )["value"],
            2,
        )
        self.assertEqual(
            project(row(extra='table:number-rows-repeated="5"'), 2)["role"], "repeated"
        )
        self.assertEqual(
            project(row(first='table:number-columns-repeated="2"'))["role"], "repeated"
        )
        self.assertEqual(
            project(
                row()
                .replace(
                    "<table:table-cell office:value-type",
                    "<table:covered-table-cell office:value-type",
                )
                .replace("</table:table-cell>", "</table:covered-table-cell>")
            )["role"],
            "covered",
        )
        span = row(
            first='table:number-matrix-rows-spanned="2" table:number-matrix-columns-spanned="1"'
        )
        self.assertEqual(
            extract(doc(span + row()), [("Local", "A1"), ("Local", "A2")]),
            [{"role": "matrix"}] * 2,
        )

    def test_refuses_ambiguous_documents(self):
        with self.assertRaises(FlatError):
            project(row(extra='table:number-rows-repeated="0"'))
        with self.assertRaises(FlatError):
            extract(b"<!DOCTYPE office:document>" + doc(row()), [("Local", "A1")])
        with self.assertRaises(FlatError):
            extract(doc(row()), [("Local", "A1"), ("Local", "A1")])
