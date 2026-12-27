/** The reviewed locations and the examples have separate lifetimes. An
 * edition update requires rechecking the bindings in reader.test.ts. */
export const identity = {
  pdfSha256: "3742ae2573fcf2eec6878ee345bf540541b77df47f09a57603851ca2d02dfa13",
  textSha256:
    "8a5170f9a812c92ef60d5300b6c9bf848dfc48d813fc45665e79e76f6f7364e3",
  reviewSha256:
    "90ca4393e20963f2770cc7ecc9f814f3760b731915230214bebbaa0a4788f790",
  locationsSha256:
    "eac0c0463a571f88d1336eaf8d97a5f9b50aa108b90897ff9a9acd48b1f89fab",
};

export type ReaderExample =
  | { status: "paired" }
  | { status: "limited" | "policy" | "review" | "deferred"; note: string };

const paired = { status: "paired" } as const;
const limited = (note: string): ReaderExample => ({ status: "limited", note });

/** Each paired, limited or policy entry has two or more explicit inputs
 * in reader.test.ts. Never infer coverage from a range of clause numbers. */
export const examples: Readonly<Record<string, ReaderExample>> = {
  "MCE-001": paired,
  "MCE-002": {
    status: "deferred",
    note: "The referenced W3C editions need a separate review.",
  },
  "MCE-003": limited(
    "The examples check prefix scope. XML Base and other XML requirements need separate checks.",
  ),
  "MCE-004": limited(
    "The reader uses fixed capabilities for each part. Hosts cannot supply their own set.",
  ),
  "MCE-005": limited(
    "Nested directives stay inactive. The original download retains the extension bytes.",
  ),
  "MCE-006": limited(
    "The reader recognizes specific extension names and parents in the parts it reads.",
  ),
  "MCE-007": limited(
    "These examples cover worksheets. Separate package tests cover links and content types.",
  ),
  "MCE-008": paired,
  "MCE-009": paired,
  "MCE-010": limited(
    "Recognizing a vocabulary does not prove support for every element and attribute in it.",
  ),
  "MCE-011": {
    status: "review",
    note: "This entry concerns how to read the specification’s examples.",
  },
  "MCE-012": paired,
  "MCE-013": paired,
  "MCE-014": paired,
  "MCE-015": paired,
  "MCE-016": paired,
  "MCE-017": paired,
  "MCE-018": paired,
  "MCE-019": paired,
  "MCE-020": paired,
  "MCE-021": paired,
  "MCE-022": paired,
  "MCE-023": paired,
  "MCE-024": paired,
  "MCE-025": paired,
  "MCE-026": limited(
    "Following the note in §7.6, the reader applies the namespace restriction in §7.4 to Requires.",
  ),
  "MCE-027": paired,
  "MCE-028": paired,
  "MCE-029": paired,
  "MCE-030": limited(
    "Only the designated extension positions in consumed parts have been checked.",
  ),
  "MCE-031": {
    status: "review",
    note: "This concerns the host specification’s choice of extension points.",
  },
  "MCE-032": limited(
    "Examples switch the required namespace. The reader’s capabilities remain fixed.",
  ),
  "MCE-033": limited(
    "An unmet requirement stops the import. Continuing after reporting it is outside this reader’s scope.",
  ),
  "MCE-034": paired,
  "MCE-035": paired,
  "MCE-036": limited(
    "The examples compare reader events and diagnostics for selected inputs. Full XML equivalence remains open.",
  ),
  "MCE-037": paired,
  "MCE-038": paired,
  "MCE-039": paired,
  "MCE-040": paired,
  "MCE-041": paired,
  "MCE-042": paired,
  "MCE-043": paired,
  "MCE-044": paired,
  "MCE-045": paired,
  "MCE-046": paired,
  "MCE-047": paired,
  "MCE-048": paired,
  "MCE-049": paired,
  "MCE-050": paired,
  "MCE-051": paired,
  "MCE-052": limited(
    "The original download retains the extension. The reader omits it from worksheet events and new files.",
  ),
  "MCE-053": paired,
  "MCE-054": paired,
  "MCE-055": {
    status: "policy",
    note: "Dattam follows the overview in §9.1 and refuses an unmet requirement on an ordinary active element. See also §9.4.",
  },
};
