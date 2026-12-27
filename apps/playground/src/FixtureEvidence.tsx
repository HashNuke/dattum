import { SourceReview } from "./SourceReview";
import { useState } from "react";
import { matchesEvidence, xmlCheck } from "./compatibility";
import {
  constraints,
  declarationNames,
  targetEvidence,
  type Field,
} from "./schema-evidence";
import inventory from "./schema-summary.json";
import "./fixture-evidence.css";

/** Keep this past validation scoped to a specific export. Nothing in this
 * view sends a user's file to a validator or claims to have inspected it. */
export function FixtureEvidence() {
  const [choice, choose] = useState("ecma");
  const [name, select] = useState("CT_Cell");
  const strict = choice === "strict";
  const profile = strict ? inventory.strict : inventory.transitional;
  const title = strict ? "Strict" : "Transitional";
  const example = profile.examples.find((d) => d.name === name);
  return (
    <details className="fixture-evidence">
      <summary>Fixture verification</summary>
      <p>
        These results apply to a sample export. Your file has not been
        validated.
      </p>
      <label>
        Validation target
        <select value={choice} onChange={(event) => choose(event.target.value)}>
          <option value="ecma">ECMA-376 Transitional</option>
          <option value="strict">ECMA-376 Strict</option>
          <option value="iso">ISO/IEC 29500 (2026)</option>
        </select>
      </label>
      {matchesEvidence(xmlCheck, targetEvidence(choice)) ? (
        <>
          <p>Seven XML parts passed for edited-output.xlsx only.</p>
          <details>
            <summary>Validation details</summary>
            <p>
              {xmlCheck.edition} · {xmlCheck.validator}
            </p>
            <p>SHA-256 · {xmlCheck.artifact}</p>
          </details>
        </>
      ) : (
        <p>No validation recorded for this edition.</p>
      )}
      {choice === "iso" ? (
        <p>ISO source files are unavailable.</p>
      ) : (
        <div role="region" aria-label="Schema example">
          <label>
            Schema declaration
            <select
              value={name}
              onChange={(event) => select(event.target.value)}
            >
              {declarationNames.map((n) => (
                <option key={n}>{n}</option>
              ))}
            </select>
          </label>
          <p>
            {profile.file} · Part {profile.part} · {title}
          </p>
          {example ? (
            <>
              <code>{profile.namespace}</code>
              {example.context.map((group, i) => {
                const context: {
                  kind: string;
                  min?: string;
                  max?: string;
                  base?: string;
                } = group;
                return (
                  <p key={i}>
                    {context.kind} {context.base?.split("}").pop()}{" "}
                    {constraints(context)}
                  </p>
                );
              })}
              <Fields fields={example.fields} />
            </>
          ) : (
            <p>No declaration in {title}.</p>
          )}
          <p>
            {inventory.common} shared names in sml.xsd.{" "}
            {inventory.transitional.only.join(" and ")} appear only in
            Transitional.
          </p>
          <p>
            Matching names can have different rules. These examples show schema
            definitions only.
          </p>
          <details>
            <summary>Source archives</summary>
            {inventory.sources.map((source) => (
              <p key={source.part}>
                <strong>ECMA-376 Part {source.part}</strong> · Edition{" "}
                {source.edition} · {source.publication}
                <br />
                {source.schemas
                  ? source.schemas + " schemas · " + source.nodes + " nodes"
                  : "Compatibility rules in prose"}
                <br />
                SHA-256 · <code>{source.sha256}</code>
              </p>
            ))}
            <p>
              Both profiles use Part 2 for packaging and Part 3 for markup
              compatibility.
            </p>
          </details>
          <SourceReview strict={strict} />
        </div>
      )}
    </details>
  );
}

function Fields({ fields }: { fields: Field[] }) {
  return (
    <table>
      <thead>
        <tr>
          <th scope="col">Name</th>
          <th scope="col">Declaration</th>
        </tr>
      </thead>
      <tbody>
        {fields.map((field, i) => (
          <tr key={i}>
            <th scope="row">
              <code>{field.name}</code>
            </th>
            <td>
              {field.kind} {field.type?.split("}").pop()}
              {field.ref && <code>{field.ref}</code>}
              {constraints(field) && <span>{constraints(field)}</span>}
            </td>
          </tr>
        ))}
      </tbody>
    </table>
  );
}
