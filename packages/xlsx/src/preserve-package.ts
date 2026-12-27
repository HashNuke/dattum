import type { decodeParts } from "./import.js";
import { checkAttributes } from "./preserve-attributes.js";
import { changeXml, requireProfile } from "./preserve-xml.js";
import { pkgNS, typesNS, type Parts } from "./xml.js";

const manifest = "[Content_Types].xml";

function admit(ok: unknown): asserts ok {
  requireProfile(ok, "package");
}

/** openPackage validates effective types, IDs and targets. Also check the
 * physical streams here. A skipped relationship or an unused content type
 * must not introduce another owner that the worksheet editor never sees. */
function checkStream(bytes: Uint8Array, namespace: string) {
  changeXml(bytes, {
    open({ tag, path }) {
      admit(tag.uri === namespace);
      switch (path) {
        case "Types":
        case "Relationships":
          checkAttributes(tag, [], "package");
          break;
        case "Relationships/Relationship":
          checkAttributes(
            tag,
            ["Id", "Type", "Target", "TargetMode"],
            "package",
          );
          admit(
            (tag.attributes.TargetMode?.value ?? "Internal") === "Internal",
          );
          break;
        case "Types/Override":
          checkAttributes(tag, ["PartName", "ContentType"], "package");
          break;
        case "Types/Default": {
          checkAttributes(tag, ["Extension", "ContentType"], "package");
          const ext = tag.attributes.Extension.value.toLowerCase(),
            mime = tag.attributes.ContentType.value.toLowerCase();
          admit(
            (ext === "rels" &&
              mime ===
                "application/vnd.openxmlformats-package.relationships+xml") ||
              // The Open XML SDK can declare the main workbook type as the
              // XML default. openPackage still verifies every effective type
              // after applying the worksheet and style overrides.
              (ext === "xml" &&
                (mime === "application/xml" ||
                  mime ===
                    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")),
          );
          break;
        }
        default:
          admit(false);
      }
    },
  });
}

/** Resolve by relationship owner and ID, never by a conventional ZIP path.
 * Require every part and relationship exactly once, including empty owners.
 * The decoder returns consumed worksheet links in workbook order. */
export function preservationGraph(
  parts: Parts,
  { pkg, document }: ReturnType<typeof decodeParts>,
) {
  const { profile, workbook, links, relationshipOwners } = pkg;
  const book = workbook.path,
    owned = links.get(book);
  admit(
    !pkg.signatureParts.size &&
      !pkg.external.length &&
      relationshipOwners.size === 2 &&
      links.size === 2 &&
      links.get("")?.size === 1 &&
      owned,
  );
  const seen = new Set([manifest, ...relationshipOwners.keys(), book]);
  checkStream(parts.get(manifest)!, typesNS);
  for (const name of relationshipOwners.keys())
    checkStream(parts.get(name)!, pkgNS);
  const sheets: { id: string; path: string }[] = [];
  let styles: string | undefined, strings: string | undefined;
  admit(
    document.observedParts[0] === workbook &&
      document.observedParts.length === owned.size + 1,
  );
  for (const link of document.observedParts.slice(1)) {
    const { id, path, type } = link;
    admit(owned.get(id) === link && !seen.has(path));
    seen.add(path);
    switch (type) {
      case profile.relNS + "/worksheet":
        sheets.push({ id, path });
        break;
      case profile.relNS + "/styles":
        admit(!styles);
        styles = path;
        break;
      case profile.relNS + "/sharedStrings":
        admit(!strings);
        strings = path;
        break;
      default:
        admit(false);
    }
  }
  admit(
    sheets.length === document.workbook.sheets.length &&
      seen.size === parts.size,
  );
  return { profile, book, sheets, styles, strings };
}
