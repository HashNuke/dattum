import type { XlsxCompatibility } from "@dattam/xlsx";
import { compatibilityReview } from "./compatibility-review";

/** Shared by the spreadsheet's import review and the workbook example. */
export function CompatibilityReview({ report }: { report: XlsxCompatibility }) {
  const review = compatibilityReview(report);
  return (
    <>
      {review.differentValues && (
        <p>
          <strong>Another app may show different cell values.</strong>
        </p>
      )}
      <details>
        <summary>{review.summary}</summary>
        <p>Part numbers follow the order in the original file.</p>
        {review.limit && <p>{review.limit}</p>}
        <ol>
          {review.details.map(({ id, title, messages }) => (
            <li key={id}>
              <strong>{title}</strong>
              {messages.map((message) => (
                <small key={message}>{message}</small>
              ))}
            </li>
          ))}
        </ol>
      </details>
    </>
  );
}
