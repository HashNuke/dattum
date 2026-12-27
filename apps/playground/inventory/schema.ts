import { createHash } from "node:crypto";
import { SaxesParser } from "saxes";

const namespace = "http://www.w3.org/2001/XMLSchema";
const names = new Set(["ref", "base", "type", "itemType", "memberTypes"]);

type Reference = { property: string; name: string };
type Source = { part: number; sha256: string; file: string };
export type SchemaNode = {
  id: string;
  path: string;
  parent?: string;
  kind: string;
  name?: string;
  attributes: Record<string, string>;
  references: Reference[];
};
export type Schema = Source & { namespace: string; nodes: SchemaNode[] };

/** Inventory the verified XSD inputs without expanding references recursively.
 * Structural ordinals also give anonymous types and repeated local names a key.
 * Retain lexical attributes beside expanded names for later edition comparisons.
 */
export function readSchema(source: Source, xml: string): Schema {
  const parser = new SaxesParser({ xmlns: true });
  const nodes: SchemaNode[] = [];
  const stack: { node: SchemaNode; counts: Map<string, number> }[] = [];
  let target = "";
  function expand(value: string) {
    const colon = value.indexOf(":");
    const prefix = colon < 0 ? "" : value.slice(0, colon);
    const uri = parser.resolve(prefix);
    if (prefix && !uri) throw Error("Unbound schema prefix " + prefix);
    return "{" + (uri ?? "") + "}" + value.slice(colon + 1);
  }
  parser.on("doctype", () => {
    throw Error("Unexpected DOCTYPE in schema");
  });
  parser.on("opentag", (tag) => {
    const kind = tag.local;
    const owner = stack.at(-1);
    if (tag.uri !== namespace || (!owner && kind !== "schema"))
      throw Error("Unexpected schema vocabulary in " + source.file);
    const index = (owner?.counts.get(kind) ?? 0) + 1;
    owner?.counts.set(kind, index);
    const path = (owner?.node.path ?? "") + "/" + kind + "[" + index + "]";
    const attributes: Record<string, string> = {};
    const references: Reference[] = [];
    for (const a of Object.values(tag.attributes)) {
      if (a.uri === "http://www.w3.org/2000/xmlns/") continue;
      attributes[a.name] = a.value;
      if (names.has(a.name)) {
        for (const value of a.value.trim().split(/\s+/))
          references.push({ property: a.name, name: expand(value) });
      }
    }
    if (!owner) target = attributes.targetNamespace ?? "";
    const id = createHash("sha256")
      .update(
        JSON.stringify([source.sha256, source.part, source.file, target, path]),
      )
      .digest("hex");
    const node: SchemaNode = {
      id,
      path,
      parent: owner?.node.id,
      kind,
      attributes,
      references,
    };
    if (attributes.name) {
      const defaultForm = nodes[0]?.attributes[kind + "FormDefault"];
      const local =
        stack.length > 1 && (kind === "attribute" || kind === "element");
      const qualified =
        !local || (attributes.form ?? defaultForm) === "qualified";
      node.name = "{" + (qualified ? target : "") + "}" + attributes.name;
    }
    nodes.push(node);
    stack.push({ node, counts: new Map() });
  });
  parser.on("closetag", () => {
    stack.pop();
  });
  parser.write(xml).close();
  return { ...source, namespace: target, nodes };
}

/** XSD types share a symbol space. A global element and a type can have
 * the same expanded name. Keep external dependencies visible and inert.
 */
export function linkSchemas(files: Schema[]) {
  const symbols = new Map<string, string>();
  for (const file of files)
    for (const node of file.nodes) {
      if (!node.name || node.parent !== file.nodes[0].id) continue;
      const group = ["simpleType", "complexType"].includes(node.kind)
        ? "type"
        : node.kind;
      const key = group + ":" + node.name;
      if (symbols.has(key)) throw Error("Duplicate schema declaration " + key);
      symbols.set(key, node.id);
    }
  return files.flatMap((file) =>
    file.nodes.flatMap((node) =>
      node.references.map((ref) => {
        const group = ref.property === "ref" ? node.kind : "type";
        const to = ref.name.startsWith("{" + namespace + "}")
          ? "builtin"
          : (symbols.get(group + ":" + ref.name) ?? "unresolved");
        return { from: node.id, ...ref, to };
      }),
    ),
  );
}
