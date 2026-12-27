import sources from "../inventory/prose/pdf.json";
import locations from "../inventory/prose/part-three.json";
import catalog from "../inventory/prose/review.json";
import { examples, identity } from "../inventory/prose/reader";
import inventory from "./schema-summary.json";

const labels = {
  paired: "Paired reader examples",
  limited: "Limited reader examples",
  policy: "Dattam policy",
  review: "Review only",
  deferred: "Deferred",
};

/** Show only the examples for the reviewed document and text extraction.
 * The release tests pin the exact bytes of both indexes as well. */
export function exampleFor(key: string, review = catalog) {
  if (
    review.pdfSha256 === identity.pdfSha256 &&
    review.textSha256 === identity.textSha256 &&
    Object.hasOwn(examples, key)
  ) {
    const item = examples[key];
    return {
      status: item.status,
      label: labels[item.status],
      note: item.status === "paired" ? undefined : item.note,
      command:
        item.status === "deferred" || item.status === "review"
          ? undefined
          : "npm test -- apps/playground/inventory/prose/reader.test.ts -t " +
            key,
    };
  }
}

/** Follow the manual table of contents. Numeric JSON keys sort before text
 * keys in JS, so iterating the annotated object would reorder the clauses. */
export const sections = locations.locations.map(([key]) => {
  const ref = String(key);
  const scope = catalog.clauses[ref as keyof typeof catalog.clauses];
  return {
    ref,
    ...scope,
    cases: catalog.rules
      .filter((r) => r.ref === ref)
      .map((r) => ({ ...r, example: exampleFor(r.key) })),
  };
});

const decisions = sections.flatMap((s) => s.cases);
export const readerCounts = {
  total: decisions.length,
  linked: decisions.filter((r) => r.example?.command).length,
};

/** Keep the archive, its inner document and reviewed edition bound together.
 * A matching number alone never carries evidence to a different edition. */
export function volumeFor(part: number, documents = sources) {
  const candidates = documents.filter((s) => s.part === part);
  const original = sources.find((s) => s.part === part);
  const archive = inventory.sources.find((s) => s.part === part);
  const [document] = candidates;
  if (
    !archive ||
    !original ||
    candidates.length !== 1 ||
    archive.sha256 !== document.archiveSha256 ||
    original.document !== document.document ||
    original.pdfSha256 !== document.pdfSha256 ||
    (part === 3 &&
      (document.pdfSha256 !== catalog.pdfSha256 ||
        document.pdfSha256 !== locations.pdfSha256))
  )
    return;
  return {
    ...document,
    publication: archive.publication,
    edition: archive.edition,
  };
}

/** Review entries describe intended positive and negative witnesses.
 * They never affect the separate XML validation result. */
export function reviewFor(part: number, ref: string, documents = sources) {
  if (part === 3 && volumeFor(part, documents))
    return sections.find((c) => c.ref === ref);
}
