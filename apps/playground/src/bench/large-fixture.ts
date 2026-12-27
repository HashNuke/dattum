import { stockRow } from "./stock.ts";
import { readFileSync } from "node:fs";
import { strToU8, unzipSync, zipSync } from "fflate";
import { zip64Stock } from "./zip64-stock.ts";

/** Substitute only Stock in the independently authored package. Columns A, B, C and AZ. */
export function largeFixture(
  rows: number,
  annotation: "plain" | "unknown" | "office" = "plain",
  archive: "zip32" | "zip64" = "zip32",
) {
  if (!Number.isSafeInteger(rows) || rows < 1 || rows > 100000)
    throw RangeError("Expected 1 to 100000 rows");
  const parts = unzipSync(
    new Uint8Array(
      readFileSync(
        new URL(
          "../../../../packages/xlsx/fixtures/stock.xlsx",
          import.meta.url,
        ),
      ),
    ),
  );
  // Every annotated run has the same four populated columns and one
  // ignorable attribute per row. Only the Office descent permits a copy.
  const metrics = annotation === "office";
  // This namespace is part of the measured input bytes in archived runs.
  const uri = metrics
    ? "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
    : "urn:dattam:synthetic:row";
  const scope =
    annotation === "plain"
      ? ""
      : ' xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" xmlns:q="' +
        uri +
        '" mc:Ignorable="q"';
  const hint = metrics ? ' q:dyDescent="0.25"' : scope ? ' q:hint="1"' : "";
  const xml = [
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"' +
      scope +
      "><sheetData>",
  ];
  for (let n = 1; n <= rows; n++) {
    const [label, number, flag, total] = stockRow(n);
    xml.push(
      `<row r="${n}"${hint}><c r="A${n}" t="inlineStr"><is><t>${label}</t></is></c><c r="B${n}"><v>${number}</v></c><c r="C${n}" t="b"><v>${Number(flag)}</v></c><c r="AZ${n}"><v>${total}</v></c></row>`,
    );
  }
  xml.push("</sheetData></worksheet>");
  const stock = "xl/worksheets/sheet1.xml";
  parts[stock] = strToU8(xml.join(""));
  const options = { mtime: new Date(2000, 0, 1), level: 3 } as const;
  if (archive === "zip64") return zip64Stock(parts, stock, options);
  return zipSync(parts, options);
}
