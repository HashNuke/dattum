import { useLayoutEffect, useRef, useState } from "react";
import { sample, configuration } from "./hosts/setup.js";
import { mount as plain } from "./hosts/plain.js";
import { mount as composed } from "./hosts/composed.js";
import { mount as prebuilt } from "./hosts/prebuilt.js";
import setupCode from "./hosts/setup.js?raw";
import plainCode from "./hosts/plain.js?raw";
import composedCode from "./hosts/composed.js?raw";
import prebuiltCode from "./hosts/prebuilt.js?raw";
const choices = [
  { name: "Plain JavaScript", mount: plain, code: plainCode },
  { name: "Composed React", mount: composed, code: composedCode },
  { name: "Prebuilt React", mount: prebuilt, code: prebuiltCode },
];
export function Embedding() {
  const [name, choose] = useState(choices[0].name),
    [editor, set] = useState(() => sample()),
    [extended, toggle] = useState(false),
    [version, remount] = useState(0),
    [cleaned, record] = useState(0),
    [message, notify] = useState("");
  const host = useRef<HTMLDivElement>(null),
    area = useRef<HTMLTextAreaElement>(null);
  const current = choices.find((c) => c.name === name)!;
  const code =
    setupCode +
    "\n" +
    current.code +
    '\n// Provide <div id="sheet"></div> in the page.\nconst editor = sample();\nconst cleanup = mount(document.getElementById("sheet"), editor, configuration(editor, ' +
    extended +
    "));\n// Call cleanup() before removing the host.";
  useLayoutEffect(() => {
    const node = document.createElement("div");
    host.current!.append(node);
    const unmount = current.mount(
      node,
      editor,
      configuration(editor, extended),
    );
    notify("");
    return () => {
      node.remove();
      // The embedded React root is independent. Finish the outer commit first.
      queueMicrotask(() => {
        unmount();
        if (host.current) record((n) => n + 1);
      });
    };
  }, [current, editor, extended, version]);
  async function copy() {
    try {
      await navigator.clipboard.writeText(code);
      notify("Copied");
    } catch {
      area.current?.focus();
      area.current?.select();
      notify("Example selected. Press Ctrl+C or Command+C.");
    }
  }
  return (
    <div className="presence">
      <div className="bar">
        <h1>Embed a worksheet</h1>
        <label>
          Host type{" "}
          <select value={name} onChange={(e) => choose(e.target.value)}>
            {choices.map((c) => (
              <option key={c.name}>{c.name}</option>
            ))}
          </select>
        </label>
      </div>
      <div className="agent-actions">
        <label>
          <input
            type="checkbox"
            checked={extended}
            onChange={(e) => toggle(e.target.checked)}
          />{" "}
          Restock command
        </label>
        <button onClick={() => remount((n) => n + 1)}>Remount</button>
        <button onClick={() => set(sample("Mint"))}>Switch document</button>
        <span>{cleaned} hosts cleaned up</span>
      </div>
      <p>
        Remount keeps committed data and resets selection and drafts. Switch
        document starts a fresh sheet. Try entering ! to trigger validation.
      </p>
      <div ref={host} data-embed="" />
      <div className="bar">
        <h2>Setup example</h2>
        <button onClick={copy}>Copy example</button>
      </div>
      <span role="status">{message}</span>
      <textarea
        aria-label="Setup example"
        style={{ width: "100%", fontFamily: "monospace" }}
        ref={area}
        readOnly
        rows={12}
        value={code}
      />
    </div>
  );
}
