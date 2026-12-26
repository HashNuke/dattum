import type { ChangeSource, ChangeTarget } from "./changes.js";
import type { StoredValue } from "./workbook.js";

/** Omit the row or record ID to register a column default. */
export type FormatTarget = Readonly<
  | { column: number; row?: number; sheetId?: string }
  | { field: string; id?: string }
>;
/** Explicit host metadata. Values are scalar so the callback receives an immutable snapshot. */
export type FormatContext = Readonly<
  Record<string, string | number | boolean | null>
>;
/** A trusted synchronous display callback. Return plain text only. */
export type CellFormatter = (
  input: Readonly<{
    target: ChangeTarget;
    value: StoredValue | null | undefined;
    locale: string;
    context: FormatContext;
  }>,
) => string;
/** Versioned display policy captured by a presenter snapshot. */
export type FormatText = ((
  target: ChangeTarget,
  value: StoredValue | null | undefined,
  fallback: string,
) => string) & { readonly locale?: string };
/** Local registrations belong to one presenter and are never serialized. */
export interface CellFormatters {
  /** A cell takes precedence over its column. Replacement supersedes the prior callback.
   * @returns Idempotent removal of only this registration.
   */
  register(target: FormatTarget, callback: CellFormatter): () => void;
  /** Replace locale and context, invalidating projected display text. */
  configure(locale: string, context?: FormatContext): void;
  /** Read up to twenty most recent failure codes. No values or exception text. */
  diagnostics(): readonly string[];
}
const executing = new WeakSet<ChangeSource["getChangeRevision"]>();
export function writable(source: ChangeSource) {
  if (executing.has(source.getChangeRevision))
    throw Error("Cannot write during formatting");
}
function key(t: FormatTarget, columnOnly = false) {
  return JSON.stringify(
    "field" in t
      ? ["field", t.field, columnOnly ? null : t.id]
      : ["cell", t.sheetId, t.column, columnOnly ? null : t.row],
  );
}
export function localFormats(source: ChangeSource, invalidate: () => void) {
  type Entry = { callback: CellFormatter };
  let entries = new Map<string, Entry>();
  let locale = "en-US",
    context: FormatContext = Object.freeze({});
  let disposed = false;
  const errors: string[] = [];
  function diagnose(code: string) {
    if (errors.length === 20) errors.shift();
    errors.push(code);
  }
  function capture(): FormatText {
    return Object.freeze(Object.assign(render(), { locale }));
  }
  function render(): FormatText {
    const rules = entries,
      language = locale,
      metadata = context;
    if (!rules.size) return (_, __, fallback) => fallback;
    return (target, value, fallback) => {
      const entry = rules.get(key(target)) ?? rules.get(key(target, true));
      if (!entry) return fallback;
      const id = source.getChangeRevision;
      if (executing.has(id)) return fallback;
      executing.add(id);
      try {
        const text: unknown = entry.callback(
          Object.freeze({
            target: Object.freeze({ ...target }),
            value,
            locale: language,
            context: metadata,
          }),
        );
        if (typeof text === "string" && text.length <= 65536) return text;
        // Invalid async callbacks still need a rejection handler in JavaScript.
        if (typeof text === "object" && text !== null)
          void Promise.resolve(text).catch(() => {});
        diagnose("invalid-result");
      } catch {
        diagnose("callback-failed");
      } finally {
        executing.delete(id);
      }
      return fallback;
    };
  }
  let format = capture();
  function update() {
    format = capture();
    invalidate();
  }
  function active() {
    writable(source);
    if (disposed) throw Error("Presenter disposed");
  }
  const api: CellFormatters = {
    register(target, callback) {
      active();
      if (
        typeof callback !== "function" ||
        !target ||
        typeof target !== "object" ||
        ("field" in target
          ? typeof target.field !== "string" ||
            !target.field ||
            (target.id !== undefined && typeof target.id !== "string")
          : !Number.isSafeInteger(target.column) ||
            target.column < 0 ||
            (target.row !== undefined &&
              (!Number.isSafeInteger(target.row) || target.row < 0)) ||
            (target.sheetId !== undefined &&
              typeof target.sheetId !== "string"))
      )
        throw TypeError("Invalid formatter");
      const name = key(target);
      const entry = { callback };
      entries = new Map(entries).set(name, entry);
      update();
      return () => {
        if (disposed || entries.get(name) !== entry) return;
        active();
        entries = new Map(entries);
        entries.delete(name);
        update();
      };
    },
    configure(next, values = {}) {
      active();
      const copy = { ...values };
      if (
        typeof next !== "string" ||
        !next ||
        Object.values(copy).some(
          (v) =>
            v !== null && !["boolean", "string", "number"].includes(typeof v),
        )
      )
        throw TypeError("Invalid formatter context");
      locale = Intl.getCanonicalLocales(next)[0];
      context = Object.freeze(copy);
      update();
    },
    diagnostics: () => Object.freeze([...errors]),
  };
  return {
    api,
    get format() {
      return format;
    },
    dispose() {
      writable(source);
      disposed = true;
      entries = new Map();
      format = capture();
    },
  };
}
