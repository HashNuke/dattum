import type { SaxesAttributeNS, SaxesTagNS } from "saxes";

const base = "http://schemas.microsoft.com/office/spreadsheetml/";
const metrics = base + "2009/9/ac";
const revision = base + "2014/revision";
const view = base + "2015/revision2";

/** Private counts of omissions that a confirmed data-only copy permits.
 * No value, source path or revision identifier leaves the scanner. */
export function officeOmissions() {
  return { attributes: 0, revisions: 0, paths: 0, styles: 0 };
}
export type OfficeOmissions = ReturnType<typeof officeOmissions>;

/** Called only for an attribute the compatibility reader already removed.
 * Match the effective owner without joining a new path on every row.
 * MS-XLSX §§2.2.4.9 and 2.2.4.12 cover the metrics. The UID attributes are
 * limited to the observed worksheet and workbook view placements. */
export function officeAttribute(
  parent: string,
  name: string,
  { uri, local }: SaxesAttributeNS,
) {
  if (uri === metrics) {
    if (local === "dyDescent")
      return (
        (parent === "worksheet" && name === "sheetFormatPr") ||
        (parent === "worksheet/sheetData" && name === "row")
      );
    return (
      local === "knownFonts" && parent === "styleSheet" && name === "fonts"
    );
  }
  return (
    local === "uid" &&
    ((uri === revision && !parent && name === "worksheet") ||
      (uri === view &&
        parent === "workbook/bookViews" &&
        name === "workbookView"))
  );
}

const x15 = base + "2010/11/main";
const location = base + "2010/11/ac";
const properties = (attrs: SaxesAttributeNS[]) =>
  attrs.filter((a) => a.uri !== "http://www.w3.org/2000/xmlns/");

function single(attrs: SaxesAttributeNS[], key: string) {
  const list = properties(attrs);
  if (list.length === 1 && !list[0].uri && list[0].local === key)
    return list[0].value;
}

/** One direct child of the part root at a time. This examines physical
 * structure solely to decide about omissions. It cannot deliver events to
 * readers, select branches, or evaluate directives inside opaque content. */
export type OfficeShape = {
  child: (depth: number, tag: SaxesTagNS, attrs: SaxesAttributeNS[]) => boolean;
  finish: (office: OfficeOmissions) => void;
};

// MS-XLSX §2.2.4.9 binds each extension identifier to one payload.
// A named default has no child styles or overrides to carry forward.
const defaults = [
  {
    id: "{EB79DEF2-80B8-43E5-95BD-54CBDDF9020C}",
    uri: base + "2009/9/main",
    name: "slicerStyles",
    key: "defaultSlicerStyle",
  },
  {
    id: "{9260A510-F301-46A8-8635-F512D64BE5F5}",
    uri: x15,
    name: "timelineStyles",
    key: "defaultTimelineStyle",
  },
];

function styleList(namespace: string): OfficeShape {
  const seen = new Set<string>();
  let pending: (typeof defaults)[number] | undefined;
  return {
    child(depth, tag, attrs) {
      if (
        depth === 3 &&
        !pending &&
        tag.uri === namespace &&
        tag.local === "ext"
      ) {
        const id = single(attrs, "uri")?.toUpperCase();
        pending = defaults.find((item) => item.id === id);
        if (!pending || seen.has(pending.id)) return false;
        seen.add(pending.id);
        return true;
      }
      if (
        depth === 4 &&
        pending &&
        tag.uri === pending.uri &&
        tag.local === pending.name &&
        single(attrs, pending.key)
      ) {
        pending = undefined;
        return true;
      }
      return false;
    },
    finish(office) {
      if (seen.size && !pending) office.styles = 1;
    },
  };
}

/** A repeated singleton stays disallowed. Assigning one on completion
 * means the private count will no longer match the total of two or more. */
export function officeShape(
  root: string,
  namespace: string,
  tag: SaxesTagNS,
  attrs: SaxesAttributeNS[],
  alternative: boolean,
  resolve: (prefix: string) => string | undefined,
): OfficeShape | undefined {
  if (
    root === "styleSheet" &&
    tag.uri === namespace &&
    tag.local === "extLst" &&
    !properties(attrs).length
  )
    return styleList(namespace);
  if (root !== "workbook") return;
  if (alternative && !properties(attrs).length) {
    // MS-XLSX §2.4.67. The capability URI and the location URI differ.
    const mc = tag.uri;
    let choice = false,
      leaf = false;
    return {
      child(depth, child, values) {
        if (
          depth === 3 &&
          !choice &&
          child.uri === mc &&
          child.local === "Choice"
        ) {
          // The projection has already checked the complete prefix list.
          const names = single(values, "Requires")?.match(/[^ \t\r\n]+/g);
          if (names?.length !== 1 || resolve(names[0]) !== x15) return false;
          choice = true;
          return true;
        }
        if (
          depth === 4 &&
          choice &&
          !leaf &&
          child.uri === location &&
          child.local === "absPath" &&
          single(values, "url")
        ) {
          leaf = true;
          return true;
        }
        return false;
      },
      finish(office) {
        if (leaf) office.paths = 1;
      },
    };
  }
  if (tag.uri === revision && tag.local === "revisionPtr") {
    // MS-XLSX §§2.4.72 and 2.6.155. Never retain document IDs or versions.
    let saved = false,
      document = false;
    for (const a of properties(attrs)) {
      if (!a.uri && a.local === "revIDLastSave") saved = true;
      else if (!a.uri && a.local === "documentId") document = true;
      else if (
        !(a.uri === base + "2016/revision10" && a.local === "uidLastSave") &&
        !(
          a.uri === base + "2016/revision6" &&
          ["coauthVersionLast", "coauthVersionMax"].includes(a.local)
        )
      )
        return;
    }
    if (saved && document)
      return {
        child: () => false,
        finish(office) {
          office.revisions = 1;
        },
      };
  }
}
