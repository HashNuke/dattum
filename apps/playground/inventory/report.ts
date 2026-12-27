import { isDeepStrictEqual } from "node:util";
import { inspectArchive } from "./archive.js";
import { linkSchemas, type Schema, type SchemaNode } from "./schema.js";
import pins from "./ecma.json" with { type: "json" };
export const sources = pins;

/** Keep each vocabulary in its own symbol table. A declaration with the
 * same spelling in another edition or dialect cannot fulfill a reference. */
export function collectReport(read: (name: string) => Uint8Array) {
  const schemas = sources.flatMap((pin) =>
    inspectArchive(read(new URL(pin.source).pathname.split("/").at(-1)!), pin),
  );
  const references = sources.flatMap((pin) =>
    linkSchemas(schemas.filter((file) => file.part === pin.part)),
  );
  return {
    sources,
    schemas,
    references,
    extensions: extensionDeclarations(schemas),
  };
}

/** Link Part 1 §10 and Part 3 §8 to the local SpreadsheetML declarations.
 * The expanded element name, target type and namespace must agree. Each
 * occurrence keeps its own path for follow-up review of allowed contexts. */
export function extensionDeclarations(schemas: Schema[]) {
  return schemas.flatMap(({ file, part, namespace, nodes }) => {
    if (file !== "sml.xsd" || (part !== 1 && part !== 4)) return [];
    const index = new Map(nodes.map((node) => [node.id, node]));
    const declaration = "{" + namespace + "}extLst";
    return nodes.flatMap((node) => {
      if (
        node.kind !== "element" ||
        node.name !== declaration ||
        reference(node, "type") !== "{" + namespace + "}CT_ExtensionList"
      )
        return [];
      let parent = node.parent ? index.get(node.parent) : undefined;
      while (parent && !parent.name && parent.parent)
        parent = index.get(parent.parent);
      if (!parent?.name)
        throw Error("Missing extension-list owner at " + node.path);
      return [
        { part, declaration, owner: parent.name, id: node.id, path: node.path },
      ];
    });
  });
}

const examples = new Set([
  "CT_Cell",
  "ST_CellType",
  "CT_Sheet",
  "CT_Pane",
  "CT_LegacyDrawing",
  "ST_UnsignedShortHex",
  "CT_Font",
  "ST_CellFormulaType",
]);

const reference = (n: SchemaNode | undefined, property: string) =>
  n?.references.find((r) => r.property === property)?.name;

/** Keep the enclosing choice or restriction as well as local fields.
 * A ref identifies another declaration. Only that declaration's type
 * can describe the referenced field. An unresolved ref has no known type. */
function example(
  root: SchemaNode,
  nodes: SchemaNode[],
  referents: Map<string, SchemaNode>,
) {
  const nested = nodes.filter((n) => n.path.startsWith(root.path + "/"));
  const context = nested
    .filter((n) => ["choice", "sequence", "restriction"].includes(n.kind))
    .map((n) => ({
      kind: n.kind,
      base: reference(n, "base"),
      min: n.attributes.minOccurs,
      max: n.attributes.maxOccurs,
    }));
  const fields = nested
    .filter((n) =>
      [
        "element",
        "attribute",
        "enumeration",
        "pattern",
        "length",
        "minLength",
        "maxLength",
      ].includes(n.kind),
    )
    .map((n) => {
      const a = n.attributes;
      const ref = reference(n, "ref");
      return {
        name: a.name ?? a.ref ?? a.value,
        kind: n.kind,
        ref,
        type: reference(ref ? referents.get(n.id) : n, "type"),
        use: a.use,
        default: a.default,
        fixed: a.fixed,
        min: a.minOccurs,
        max: a.maxOccurs,
      };
    });
  return {
    name: root.attributes.name,
    kind: root.kind,
    path: root.path,
    context,
    fields,
  };
}

function dialect(schemas: Schema[], part: number) {
  const schema = schemas.find(
    (file) => file.part === part && file.file === "sml.xsd",
  );
  if (!schema) throw Error("Missing SpreadsheetML schema for Part " + part);
  const globals = schema.nodes.filter(
    (n) => n.parent === schema.nodes[0].id && !!n.name,
  );
  const files = schemas.filter((f) => f.part === part);
  const byId = new Map(files.flatMap((f) => f.nodes).map((n) => [n.id, n]));
  const referents = new Map<string, SchemaNode>();
  for (const edge of linkSchemas(files)) {
    const target = byId.get(edge.to);
    if (edge.property === "ref" && target) referents.set(edge.from, target);
  }
  const sample = globals
    .filter((n) => examples.has(n.attributes.name))
    .map((root) => example(root, schema.nodes, referents));
  const declarations = extensionDeclarations([schema]);
  const keys = globals.map((n) => n.kind + "/" + n.attributes.name);
  return {
    extensions: {
      count: declarations.length,
      worksheet: declarations.find(
        (item) => item.owner === "{" + schema.namespace + "}CT_Worksheet",
      ),
    },
    namespace: schema.namespace,
    file: schema.file,
    part,
    keys,
    examples: sample,
  };
}

/** Compare local names only. Shared spelling is not evidence that the
 * wire types, semantics or application behavior are equivalent. */
export function summary(schemas: Schema[]) {
  const a = dialect(schemas, 1),
    b = dialect(schemas, 4);
  function compare({ keys, ...other }: typeof a, target: typeof a) {
    const only = keys
      .filter((k) => !target.keys.includes(k))
      .map((k) => k.split("/")[1])
      .sort();
    return { ...other, only };
  }
  return {
    sources: sources.map(
      ({ part, source, publication, edition, sha256, schemas, nodes }) => ({
        part,
        source,
        publication,
        edition,
        sha256,
        schemas,
        nodes,
      }),
    ),
    strict: compare(a, b),
    transitional: compare(b, a),
    common: a.keys.filter((k) => b.keys.includes(k)).length,
  };
}

export function checkSummary(
  expected: ReturnType<typeof summary>,
  actual: string,
) {
  if (
    !isDeepStrictEqual(JSON.parse(JSON.stringify(expected)), JSON.parse(actual))
  )
    throw Error("Schema summary is stale. Regenerate from the pinned volumes.");
}
