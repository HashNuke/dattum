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
          Workbook, sheet, style and text parts read from this file. These names
          do not verify conformance.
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
      {session.inspect && (
        <InspectFile session={session} inspect={session.inspect} />
      )}
    </div>
  );
}
