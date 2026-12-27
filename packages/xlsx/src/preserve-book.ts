import type { SaxesTagNS } from "saxes";
import {
  officeOmissions,
  officeShape,
  type OfficeShape,
} from "./office-metadata.js";
import {
  checkAttributes,
  compatibilityNamespace,
  officeNamespace as office,
  identifier,
  optionalOffice,
  ignorable,
} from "./preserve-attributes.js";
import {
  changeXml,
  requireProfile,
  type Edit,
  type EditBudget,
  type OpenElement,
} from "./preserve-xml.js";
import type { Vocabulary } from "./vocabulary.js";

const namespaces = [
  "2014/revision",
  "2015/revision2",
  "2016/revision6",
  "2016/revision10",
].map((name) => office + name);
const calcFeatures = office + "2018/calcfeatures";
const order = [
  "workbookPr",
  "AlternateContent",
  "revisionPtr",
  "bookViews",
  "sheets",
  "calcPr",
  "extLst",
];
const bool = /^(?:0|1|false|true)$/;
const uint = (s: string) => /^\d{1,10}$/.test(s) && Number(s) <= 4294967295;

function book(ok: unknown): asserts ok {
  requireProfile(ok, "workbook");
}

/** ECMA-376 Part 1 §18.2.2. A calculation request is meaningful only in
 * automatic mode. Preserve the spelling and order of all other attributes. */
function calculation(
  { tag, start, content }: OpenElement,
  edit: Edit,
  update: boolean,
) {
  checkAttributes(tag, ["calcId", "calcMode", "fullCalcOnLoad"], "workbook");
  const { calcId, calcMode, fullCalcOnLoad: flag } = tag.attributes;
  book(!calcId || uint(calcId.value));
  book(!calcMode || calcMode.value === "auto");
  book(!flag || bool.test(flag.value));
  if (!update || flag?.value === "1" || flag?.value === "true") return;
  if (!flag) {
    const at = content - (tag.isSelfClosing ? 2 : 1);
    edit.replace(at, at, ' fullCalcOnLoad="1"');
    return;
  }
  // Walk complete quoted attributes, so a lookalike inside an xmlns URI
  // cannot be mistaken for the property on the element itself.
  const text = edit.source.slice(start, content);
  const fields =
    /[ \t\r\n]+([^ \t\r\n=]+)[ \t\r\n]*=[ \t\r\n]*("[^"]*"|'[^']*')/g;
  for (const match of text.matchAll(fields)) {
    if (match[1] !== "fullCalcOnLoad") continue;
    const end = start + match.index + match[0].length - 1;
    edit.replace(end - match[2].length + 2, end, "1");
    return;
  }
  book(false);
}

function revision(tag: SaxesTagNS, selected: Set<string>) {
  book(tag.uri === namespaces[0] && selected.has(tag.uri));
  const attrs = tag.attributes;
  book(attrs.revIDLastSave?.value === "0" && attrs.documentId?.value);
  checkAttributes(
    tag,
    ["revIDLastSave", "documentId"],
    "workbook",
    (a) =>
      selected.has(a.uri) &&
      ((a.uri === namespaces[2] &&
        ["coauthVersionLast", "coauthVersionMax"].includes(a.local) &&
        uint(a.value)) ||
        (a.uri === namespaces[3] &&
          a.local === "uidLastSave" &&
          identifier.test(a.value))),
  );
}

/** Review the physical workbook, including optional Office annotations that
 * can contain a private path. Return relationship IDs in source sheet order.
 * Only the calculation request can change in this part. */
export function preserveBook(
  bytes: Uint8Array,
  profile: Vocabulary,
  recalculate: boolean,
  budget?: EditBudget,
) {
  let selected: Set<string>,
    prefix = "",
    last = -1,
    afterSheets = -1;
  let views = 0,
    hasCalculation = false,
    identifiers = false;
  let alternate: OfficeShape | undefined;
  const ids = new Set<number>();
  const omissions = officeOmissions(),
    sheets: string[] = [];
  let feature = 0;
  const ext = "workbook/extLst/ext";
  const output = changeXml(bytes, {
    budget,
    open(node, edit, resolve) {
      const { tag, path } = node;
      const { attributes: attrs, local, uri } = tag;
      if (path === "workbook") {
        book(uri === profile.sheetNS);
        checkAttributes(tag, ["conformance"], "workbook", ignorable);
        book((attrs.conformance?.value ?? "transitional") === profile.dialect);
        selected = optionalOffice(tag, namespaces, "workbook");
        prefix = tag.prefix ? tag.prefix + ":" : "";
        return;
      }
      if (path === "workbook/" + local) {
        const index = order.indexOf(local);
        book(index > last);
        last = index;
      }
      if (path === "workbook/AlternateContent") {
        book(uri === compatibilityNamespace);
        alternate = officeShape(
          "workbook",
          profile.sheetNS,
          tag,
          Object.values(attrs),
          true,
          resolve,
        );
        book(alternate);
        return;
      }
      if (alternate) {
        book(
          alternate.child(path.split("/").length, tag, Object.values(attrs)),
        );
        return;
      }
      if (path === "workbook/revisionPtr") {
        revision(tag, selected);
        identifiers = true;
        return;
      }
      if (path === ext + "/calcFeatures") {
        book(uri === calcFeatures && feature === 1);
        checkAttributes(tag, [], "workbook");
        feature++;
        return;
      }
      if (path === ext + "/calcFeatures/feature") {
        book(
          uri === calcFeatures &&
            feature === 2 &&
            attrs.name?.value === "microsoft.com:RD",
        );
        checkAttributes(tag, ["name"], "workbook");
        feature++;
        return;
      }
      book(uri === profile.sheetNS);
      switch (path) {
        case "workbook/workbookPr":
          checkAttributes(tag, ["date1904"], "workbook");
          book(!attrs.date1904 || bool.test(attrs.date1904.value));
          break;
        case "workbook/bookViews":
        case "workbook/sheets":
        case "workbook/extLst":
          checkAttributes(tag, [], "workbook");
          break;
        case "workbook/bookViews/workbookView":
          book(++views === 1);
          checkAttributes(tag, [], "workbook", (a) => {
            if (
              a.uri !== namespaces[1] ||
              !selected.has(a.uri) ||
              a.local !== "uid" ||
              !identifier.test(a.value)
            )
              return false;
            identifiers = true;
            return true;
          });
          break;
        case "workbook/sheets/sheet": {
          checkAttributes(
            tag,
            ["name", "sheetId", "state"],
            "workbook",
            (a) => a.uri === profile.relNS && a.local === "id",
          );
          const link = Object.values(attrs).find(
            (a) => a.uri === profile.relNS && a.local === "id",
          )?.value;
          // MS-OI29500 §2.1.578. Numeric uniqueness matters even when
          // distinct XML strings (such as 1 and 01) identify the sheets.
          const id = Number(attrs.sheetId?.value);
          book(
            link &&
              link.length <= 255 &&
              !sheets.includes(link) &&
              attrs.name?.value &&
              uint(attrs.sheetId?.value) &&
              id >= 1 &&
              id <= 65534 &&
              !ids.has(id),
          );
          ids.add(id);
          book(!attrs.state || attrs.state.value === "visible");
          sheets.push(link);
          break;
        }
        case "workbook/calcPr":
          hasCalculation = true;
          calculation(node, edit, recalculate);
          break;
        case ext:
          book(
            feature === 0 &&
              attrs.uri?.value.toUpperCase() ===
                "{B58B0392-4F1F-4190-BB64-5DF3571DCE5F}",
          );
          checkAttributes(tag, ["uri"], "workbook");
          feature++;
          break;
        default:
          book(false);
      }
    },
    close(node, edit) {
      switch (node.path) {
        case "workbook/AlternateContent":
          alternate!.finish(omissions);
          alternate = undefined;
          book(omissions.paths === 1);
          break;
        case "workbook/bookViews":
          book(views === 1);
          break;
        case "workbook/extLst":
          book(feature === 3);
          break;
        case "workbook/sheets":
          afterSheets = node.end;
          break;
        case "workbook":
          book(afterSheets > 0 && sheets.length > 0);
          if (recalculate && !hasCalculation) {
            // The admitted profile has no intermediate defined names,
            // external references or function groups (§18.2.27).
            edit.replace(
              afterSheets,
              afterSheets,
              "<" + prefix + 'calcPr fullCalcOnLoad="1"/>',
            );
          }
          break;
      }
    },
  });
  book(sheets.length);
  return { bytes: output, sheets, location: omissions.paths > 0, identifiers };
}
