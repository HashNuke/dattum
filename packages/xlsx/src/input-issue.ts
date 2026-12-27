/** Only stable categories and a diagnostic cross the worker boundary. */
export class InputIssue extends Error {
  constructor(
    readonly code:
      "conflict" | "unsupported" | "protected" | "corrupt" | "limit",
    message: string,
  ) {
    super(message);
  }
}

/** Public import failures use fixed copy. XML errors can contain arbitrary
 * identifiers, attribute values or source locations from the input. */
export function inputFailure(cause: unknown) {
  const code = cause instanceof InputIssue ? cause.code : "corrupt";
  const messages = {
    corrupt: "The XLSX package is incomplete or damaged.",
    conflict: "Conflicting package declarations or relationships.",
    unsupported: "This workbook uses an unsupported format or feature.",
    protected: "Protected workbooks cannot be opened.",
    limit: "This workbook exceeds the local import limits.",
  };
  const details = new Set([
    "Expected an unencrypted XLSX archive",
    "Workbook conformance disagrees with its dialect",
    "Unsupported external relationship",
    "Active or linked workbook content is unsupported",
    "Unsupported package XML encoding",
    "ZIP64 workbooks are unsupported",
    "Unsupported spreadsheet compatibility markup",
    "Encrypted ZIP entries cannot be opened",
    "Protected Office packages cannot be opened",
  ]);
  return {
    code,
    error:
      cause instanceof InputIssue && details.has(cause.message)
        ? cause.message
        : messages[code],
  };
}
