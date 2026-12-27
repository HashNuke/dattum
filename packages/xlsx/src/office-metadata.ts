import type { SaxesAttributeNS } from "saxes";

const base = "http://schemas.microsoft.com/office/spreadsheetml/";
const metrics = base + "2009/9/ac";
const revision = base + "2014/revision";
const view = base + "2015/revision2";

/** Private counts of omissions that a confirmed data-only copy permits.
 * No value, source path or revision identifier leaves the scanner. */
export function officeOmissions() {
  return { attributes: 0 };
}
export type OfficeOmissions = ReturnType<typeof officeOmissions>;

/** Called only for an attribute the compatibility reader already removed.
 * Match the effective owner without joining a new path on every row.
 * MS-XLSX §§2.2.4.9 and 2.2.4.12 cover the metrics. The UID attributes are
 * limited to the observed worksheet and workbook view placements. */
export function officeAttribute(
  parent: string,
  name: string,
  { uri, local }: SaxesAttributeNS,
) {
  if (uri === metrics) {
    if (local === "dyDescent")
      return (
        (parent === "worksheet" && name === "sheetFormatPr") ||
        (parent === "worksheet/sheetData" && name === "row")
      );
    return (
      local === "knownFonts" && parent === "styleSheet" && name === "fonts"
    );
  }
  return (
    local === "uid" &&
    ((uri === revision && !parent && name === "worksheet") ||
      (uri === view &&
        parent === "workbook/bookViews" &&
        name === "workbookView"))
  );
}
