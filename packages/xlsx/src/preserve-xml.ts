import { SaxesParser, type SaxesTagNS } from "saxes";
import { InputIssue } from "./input-issue.js";
import { expandedPartLimit } from "./limit.js";
import type { XlsxPreservationReason as Refusal } from "./preserve.js";
export type { Refusal };

export class PreservationIssue extends Error {
  constructor(readonly reason: Refusal) {
    super(reason);
  }
}

export function requireProfile(ok: unknown, reason: Refusal): asserts ok {
  if (!ok) throw new PreservationIssue(reason);
}

export type OpenElement = {
  tag: SaxesTagNS;
  /** Raw local names. Callers must also compare each namespace URI. */
  path: string;
  /** JavaScript string offsets of the opening tag and first content character. */
  start: number;
  content: number;
};
export type ElementSpan = OpenElement & {
  /** Start of the closing tag (or end of an empty tag) and first character after it. */
  close: number;
  end: number;
};
export type Edit = {
  source: string;
  /** Submit ordered, non-overlapping replacements against the original text. */
  replace(from: number, to: number, value: string): void;
};
/** Reserve the fixed parts once. Each rewritten part consumes its final size. */
export type EditBudget = { remaining: number; partLimit?: number };
type Visitor = {
  budget?: EditBudget;
  /** XML-decoded content. Markup-sensitive edits also inspect the physical span. */
  text?(node: OpenElement, value: string): void;
  open?(
    node: OpenElement,
    edit: Edit,
    resolve: (prefix: string) => string | undefined,
  ): void;
  close?(node: ElementSpan, edit: Edit): void;
};
const decoder = new TextDecoder("utf-8", { fatal: true, ignoreBOM: true });
const encoder = new TextEncoder();

/** saxes positions are UTF-16 indices. Convert offsets monotonically, retaining
 * the BOM and original CRLF bytes. A cut must be on a code point boundary. */
function splices(bytes: Uint8Array, source: string, budget?: EditBudget) {
  const capacity = Math.min(
    expandedPartLimit,
    budget?.partLimit ?? Infinity,
    budget?.remaining ?? Infinity,
  );
  function checkSize(n: number) {
    if (n > capacity)
      throw new InputIssue("limit", "Edited workbook exceeds expansion limits");
  }
  const ranges: { from: number; to: number; value: Uint8Array }[] = [];
  let index = 0,
    offset = 0,
    size = bytes.length;
  function advance(to: number) {
    requireProfile(
      Number.isInteger(to) && to >= index && to <= source.length,
      "xml",
    );
    while (index < to) {
      const c = source.charCodeAt(index++);
      if (c < 128) offset++;
      else if (c < 2048) offset += 2;
      else if (c >= 0xd800 && c <= 0xdbff) {
        index++;
        offset += 4;
      } else offset += 3;
    }
    requireProfile(index === to && offset <= bytes.length, "xml");
    return offset;
  }
  function replace(start: number, end: number, text: string) {
    const from = advance(start),
      to = advance(end);
    // The untouched suffix can still shrink. Only the prefix through this
    // edit is irrevocable. Bound it before retaining another encoded value.
    const prefix = from + size - bytes.length;
    checkSize(prefix + text.length);
    const value = encoder.encode(text);
    checkSize(prefix + value.length);
    size += value.length - (to - from);
    ranges.push({ from, to, value });
  }
  function finish() {
    checkSize(size);
    if (budget) budget.remaining -= size;
    if (!ranges.length) return bytes;
    const result = new Uint8Array(size);
    let read = 0,
      write = 0;
    for (const { from, to, value } of ranges) {
      result.set(bytes.subarray(read, from), write);
      write += from - read;
      result.set(value, write);
      write += value.length;
      read = to;
    }
    result.set(bytes.subarray(read), write);
    return result;
  }
  return { edit: { source, replace }, finish };
}

/** Walk physical tags, including extensions hidden by compatibility projection.
 * Never reserialize untouched XML. Callers guard the vocabulary for each part. */
export function changeXml(bytes: Uint8Array, visitor: Visitor) {
  let source: string;
  try {
    source = decoder.decode(bytes);
  } catch {
    throw new PreservationIssue("xml");
  }
  const { edit, finish } = splices(bytes, source, visitor.budget);
  const stack: OpenElement[] = [];
  const parser = new SaxesParser({ xmlns: true });
  const refuse = () => {
    throw new PreservationIssue("xml");
  };
  parser.on("error", refuse);
  parser.on("doctype", refuse);
  parser.on("processinginstruction", refuse);
  parser.on("xmldecl", (d) => {
    if (
      d.version !== "1.0" ||
      (d.encoding && d.encoding.toLowerCase() !== "utf-8")
    )
      refuse();
  });
  const checkText = (s: string) => {
    const current = stack.at(-1);
    if (current) visitor.text?.(current, s);
    const name = current?.tag.local;
    if (name !== "t" && name !== "v" && name !== "f" && /[^ \t\r\n]/.test(s))
      refuse();
  };
  parser.on("text", checkText);
  parser.on("cdata", checkText);
  function tagStart() {
    const at = source.lastIndexOf("<", parser.position - 1);
    requireProfile(at >= 0 && source[parser.position - 1] === ">", "xml");
    return at;
  }
  const resolve = (prefix: string) => parser.resolve(prefix);
  parser.on("opentag", (tag) => {
    if (stack.length >= 64) refuse();
    const parent = stack.at(-1);
    const node = {
      tag,
      path: parent ? parent.path + "/" + tag.local : tag.local,
      start: tagStart(),
      content: parser.position,
    };
    stack.push(node);
    visitor.open?.(node, edit, resolve);
  });
  parser.on("closetag", (tag) => {
    const node = stack.pop()!;
    const end = parser.position,
      close = tag.isSelfClosing ? end : tagStart();
    visitor.close?.({ ...node, close, end }, edit);
  });
  parser.write(source).close();
  return finish();
}

/** Replace the value of an existing attribute in an already parsed tag.
 * Namespaces, ordering, quotes and whitespace stay byte-identical. */
export function replaceAttribute(
  edit: Edit,
  { start, content }: Pick<OpenElement, "start" | "content">,
  name: string,
  value: string,
) {
  // Walk complete quoted attributes, so a lookalike inside an xmlns URI
  // cannot be mistaken for the property on the element itself.
  const text = edit.source.slice(start, content);
  const fields =
    /[ \t\r\n]+([^ \t\r\n=]+)[ \t\r\n]*=[ \t\r\n]*("[^"]*"|'[^']*')/g;
  for (const match of text.matchAll(fields)) {
    if (match[1] !== name) continue;
    const end = start + match.index + match[0].length - 1;
    edit.replace(end - match[2].length + 2, end, value);
    return;
  }
  throw new PreservationIssue("xml");
}
