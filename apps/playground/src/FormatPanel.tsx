import { useLayoutEffect, useState, useSyncExternalStore } from "react";
import type { RecordPresenter } from "@dattam/core";
import { reserved, stockFormatters } from "./stock-formatters.js";

export function FormatPanel({ view }: { view: RecordPresenter }) {
  const [style, choose] = useState<"default" | keyof typeof stockFormatters>(
    "default",
  );
  const [override, toggle] = useState(false);
  const [locale, configure] = useState("en-US");
  const { formatters } = view;
  useLayoutEffect(
    () => formatters.configure(locale, { unit: "units" }),
    [locale, formatters],
  );
  useLayoutEffect(() => {
    if (style !== "default")
      return formatters.register({ field: "stock" }, stockFormatters[style]);
  }, [style, formatters]);
  useLayoutEffect(() => {
    if (override)
      return formatters.register({ id: "p1", field: "stock" }, reserved);
  }, [override, formatters]);
  const snapshot = useSyncExternalStore(view.subscribe, view.getSnapshot);
  const row = snapshot.state.rows.find((r) => r.id === "p1")!;
  const text = snapshot.format(
    { id: "p1", field: "stock" },
    row.stock,
    String(row.stock),
  );
  return (
    <details className="copy-options">
      <summary>JavaScript formatters</summary>
      <div>
        <label>
          Stock display{" "}
          <select
            value={style}
            onChange={(e) => choose(e.target.value as typeof style)}
          >
            <option value="default">Default</option>
            <option value="units">Units</option>
            <option value="currency">Currency</option>
            <option value="markup">Literal markup</option>
            <option value="throw">Throw an error</option>
          </select>
        </label>
        <label>
          Format locale{" "}
          <select value={locale} onChange={(e) => configure(e.target.value)}>
            <option value="en-US">English (US)</option>
            <option value="de-DE">German</option>
          </select>
        </label>
        <label>
          <input
            type="checkbox"
            checked={override}
            onChange={(e) => toggle(e.target.checked)}
          />
          Override p1
        </label>
      </div>
      <p>
        p1.stock · Stored {JSON.stringify(row.stock)} · Displayed {text}
      </p>
      {style === "throw" && (
        <p>Falling back to stored values · {formatters.diagnostics().at(-1)}</p>
      )}
    </details>
  );
}
