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
