import { useState } from "react";
import { readerCounts, reviewFor, sections, volumeFor } from "./prose-evidence";
import inventory from "./schema-summary.json";

/** This offline browser displays the evidence catalog only. No user XML,
 * standards text or external source requests are needed. */
export function SourceReview({ strict }: { strict: boolean }) {
  const [part, choose] = useState(3);
  const [ref, select] = useState("7.5");
  const [key, pick] = useState("");
  const source = volumeFor(part);
  const section = reviewFor(part, ref);
  const entry = section?.cases.find((r) => r.key === key) ?? section?.cases[0];
  const extensions = (strict ? inventory.strict : inventory.transitional)
    .extensions;
  return (
    <details>
      <summary>Standard clauses</summary>
      <div role="region" aria-label="Source review">
        <label>
          Standard part
          <select value={part} onChange={(e) => choose(Number(e.target.value))}>
            <option value="1">1 · Core markup</option>
            <option value="2">2 · Packaging</option>
            <option value="3">3 · Markup compatibility</option>
            <option value="4">4 · Transitional markup</option>
          </select>
        </label>
        {source ? (
          <>
            <p>
              ECMA-376 · Edition {source.edition} · {source.publication}
              <br />
              {source.pages.toLocaleString("en-US")} pages ·{" "}
              {source.outlines.toLocaleString("en-US")} bookmarks
            </p>
            {section ? (
              <>
                <p>
                  {readerCounts.linked} of {readerCounts.total} review entries
                  link to reader examples. These check selected inputs in both
                  dialects.
                </p>
                <label>
                  Clause
                  <select
                    value={ref}
                    onChange={(e) => {
                      select(e.target.value);
                      pick("");
                    }}
                  >
                    {sections.map((s) => (
                      <option key={s.ref} value={s.ref} title={s.topic}>
                        {s.ref} · {s.topic}
                      </option>
                    ))}
                  </select>
                </label>
                <p>
                  {section.kind === "informative" ? "Informative" : "Normative"}{" "}
                  · Starts on PDF page {section.page}
                </p>
                {entry ? (
                  <>
                    <label>
                      Review entry
                      <select
                        value={entry.key}
                        onChange={(e) => pick(e.target.value)}
                      >
                        {section.cases.map((item) => (
                          <option key={item.key} value={item.key}>
                            {item.key} · {item.role} · {item.kind}
                          </option>
                        ))}
                      </select>
                    </label>
                    <p>
                      <strong>{entry.summary}</strong>
                    </p>
                    <p>
                      Page {entry.from[0]}
                      {entry.from[0] !== entry.to[0] ? "–" + entry.to[0] : ""} ·
                      {entry.stage} · {entry.role}
                    </p>
                    {entry.example ? (
                      <>
                        <strong>{entry.example.label}</strong>
                        {entry.example.note && <p>{entry.example.note}</p>}
                        {entry.example.command && (
                          <>
                            <p>Run the reader tests for {entry.key}</p>
                            <code>{entry.example.command}</code>
                          </>
                        )}
                      </>
                    ) : (
                      <p>No examples linked to this edition.</p>
                    )}
                    <dl>
                      <dt>Review scenario</dt>
                      <dd>{entry.positive}</dd>
                      <dt>Counterexample</dt>
                      <dd>{entry.negative}</dd>
                    </dl>
                  </>
                ) : section.kind === "normative" ? (
                  <p>Choose a subclause for individual entries.</p>
                ) : (
                  <p>
                    Background material. This adds no conformance requirement.
                  </p>
                )}
                {ref === "8" && extensions.worksheet && (
                  <>
                    <p>
                      Part 1 §10 · {extensions.count} declarations in{" "}
                      {strict ? "Strict" : "Transitional"} sml.xsd
                    </p>
                    <code>{extensions.worksheet.declaration}</code>
                    <p>
                      <strong>Worksheet owner</strong>
                    </p>
                    <code>{extensions.worksheet.owner}</code>
                    <code>{extensions.worksheet.path}</code>
                  </>
                )}
              </>
            ) : (
              <p>
                Clause review pending. Only the source inventory is available.
              </p>
            )}
            <details>
              <summary>PDF identity</summary>
              <p>{source.document}</p>
              <code>SHA-256 · {source.pdfSha256}</code>
            </details>
          </>
        ) : (
          <p>The source for this edition is unavailable.</p>
        )}
      </div>
    </details>
  );
}
