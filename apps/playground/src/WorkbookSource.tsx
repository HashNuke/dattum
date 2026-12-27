import { columnLabels } from "./column-labels";
import { address, type Workbook } from "@dattam/core";
import { InspectFile } from "./FileContents";
import type { ImportedSession } from "./local-xlsx";
import "./workbook-source.css";

/** Show observed source metadata beside the original download. A dialect is
 * visible in the XML. The edition and verification status are independent. */
export function WorkbookSource({ session }: { session: ImportedSession }) {
  const { dialect, declaration, observedParts } = session;
  const count = observedParts.length;
  return (
    <div className="workbook-source" role="group" aria-label="Source workbook">
      <strong>XLSX {dialect === "strict" ? "Strict" : "Transitional"}</strong>
      <div>
        {declaration === "undeclared"
          ? "No declaration"
          : "Declared by workbook"}{" "}
        · Edition unknown
      </div>
      <details>
        <summary>
          {count} source {count === 1 ? "part" : "parts"}
        </summary>
        <p>
          Workbook, sheet, style, text and table parts read from this file.
          These names do not verify conformance.
        </p>
        <ol>
          {observedParts.map((part) => (
            <li key={part.path}>
              <bdi>{part.path}</bdi>
              <small>
                {part.type.slice(part.type.lastIndexOf("/") + 1)} ·{" "}
                <bdi>{part.id}</bdi>
              </small>
            </li>
          ))}
        </ol>
      </details>
      <TableSources workbook={session.workbook} />
      {session.inspect && (
        <InspectFile session={session} inspect={session.inspect} />
      )}
    </div>
  );
}

/** Use only the bindings verified on import. Unrecognized table definitions
 * still appear in the part list and the loss report. */
function TableSources({ workbook }: { workbook: Workbook }) {
  const tables = workbook.tables;
  if (!tables?.length) return null;
  return (
    <details>
      <summary>
        {tables.length} {tables.length === 1 ? "table" : "tables"}
      </summary>
      <ol>
        {tables.map((t) => {
          const sheet = workbook.sheets.find((s) => s.id === t.sheetId)!;
          const prefix = /^[a-z_][a-z0-9_]*$/i.test(sheet.name)
            ? sheet.name
            : "'" + sheet.name.replaceAll("'", "''") + "'";
          const end = address({
            row: t.row + t.rows - 1,
            column: t.column + t.columns - 1,
          });
          const rows = t.rows - 1;
          const label = columnLabels(t.fields, address(t), "literal");
          return (
            <li className="source-table" key={t.name}>
              <strong>
                <bdi>{t.name}</bdi>
              </strong>
              <small>
                <bdi>{prefix + "!" + address(t) + ":" + end}</bdi> · {rows}{" "}
                {rows === 1 ? "record" : "records"}
              </small>
              {t.product && (
                <div>
                  <bdi>
                    {label(t.product.field) +
                      " = " +
                      label(t.product.left) +
                      " × " +
                      label(t.product.right)}
                  </bdi>
                </div>
              )}
            </li>
          );
        })}
      </ol>
    </details>
  );
}
