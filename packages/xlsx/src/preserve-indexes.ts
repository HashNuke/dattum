import type { SaxesTagNS } from "saxes";
import { numberFormats } from "@dattum/core";
import {
  officeOmissions,
  officeShape,
  type OfficeShape,
} from "./office-metadata.js";
import {
  checkAttributes,
  ignorable,
  officeNamespace,
  optionalOffice,
  whitespace,
} from "./preserve-attributes.js";
import { changeXml, requireProfile } from "./preserve-xml.js";
import type { Vocabulary } from "./vocabulary.js";

function index(ok: unknown): asserts ok {
  requireProfile(ok, "package");
}
function integer(s: string) {
  index(/^\d{1,10}$/.test(s) && Number(s) <= 4294967295);
  return Number(s);
}
function attributes(tag: SaxesTagNS, ...allowed: string[]) {
  checkAttributes(tag, allowed, "package");
}

/** Count actual entries, never size an index from the producer's counters.
 * Only plain shared strings are admitted. A change to a shared string
 * would affect every reference to it, so this part stays byte-identical. */
export function stringCount(bytes: Uint8Array, profile: Vocabulary) {
  let count = 0,
    stated: number | undefined,
    unique: number | undefined,
    hasText = false;
  changeXml(bytes, {
    open({ tag, path }) {
      index(tag.uri === profile.sheetNS);
      switch (path) {
        case "sst":
          attributes(tag, "count", "uniqueCount");
          if (tag.attributes.count)
            stated = integer(tag.attributes.count.value);
          if (tag.attributes.uniqueCount)
            unique = integer(tag.attributes.uniqueCount.value);
          break;
        case "sst/si":
          attributes(tag);
          hasText = false;
          break;
        case "sst/si/t":
          index(!hasText);
          hasText = true;
          checkAttributes(tag, [], "package", whitespace);
          break;
        default:
          index(false);
      }
    },
    close({ path }) {
      if (path === "sst/si") {
        index(hasText);
        count++;
      }
    },
  });
  // ECMA-376 §18.4.9 pairs both optional counters. MS-OI29500
  // §2.1.676 imposes signed 32-bit upper bounds on the two values.
  index(
    (unique === undefined && stated === undefined) ||
      (unique === count &&
        stated !== undefined &&
        stated >= count &&
        stated <= 2147483647),
  );
  return count;
}

const sections = [
  "numFmts",
  "fonts",
  "fills",
  "borders",
  "cellStyleXfs",
  "cellXfs",
  "cellStyles",
  "extLst",
];
const itemNames = ["numFmt", "font", "fill", "border", "xf", "xf", "cellStyle"];
// MS-OI29500 §§2.1.696–713. The only admitted named style is Normal,
// with one built-in XF. Additional base styles need separate ownership.
const sectionLimits = [206, 65491, 65430, 65430, 1, 65430, 1];
const bool = /^(?:true|false|1|0)$/;
function color(tag: SaxesTagNS) {
  attributes(tag, "rgb");
  index(/^[0-9a-f]{8}$/i.test(tag.attributes.rgb?.value));
}

/** The local style writer's direct font, fill, border and alignment records.
 * Dependencies on themes and other style systems require a separate profile. */
function component(path: string, tag: SaxesTagNS) {
  const values = tag.attributes;
  switch (path) {
    case "fonts/font/b":
    case "fonts/font/i":
    case "fonts/font/u":
      attributes(tag);
      return;
    case "fonts/font/sz":
      attributes(tag, "val");
      index(
        /^\d{1,3}(?:\.\d+)?$/.test(values.val?.value) &&
          Number(values.val.value) >= 1 &&
          Number(values.val.value) <= 409.55,
      );
      return;
    case "fonts/font/name":
      attributes(tag, "val");
      index(values.val?.value && values.val.value.length <= 31);
      return;
    case "fonts/font/color":
    case "fills/fill/patternFill/fgColor":
      return color(tag);
    case "fills/fill/patternFill":
      attributes(tag, "patternType");
      index(["none", "gray125", "solid"].includes(values.patternType?.value));
      return;
    case "fills/fill/patternFill/bgColor":
      attributes(tag, "indexed");
      index(values.indexed?.value === "64");
      return;
    case "cellXfs/xf/alignment":
      attributes(tag, "horizontal", "wrapText");
      index(
        ["left", "center", "right", "general"].includes(
          values.horizontal?.value,
        ) && bool.test(values.wrapText?.value),
      );
      return;
  }
  const edge = /^borders\/border\/(\w+)(\/color)?$/.exec(path);
  index(edge);
  if (edge[2]) return color(tag);
  attributes(tag, "style");
  index(!values.style || values.style.value === "thin");
}

const flags = [
  "applyNumberFormat",
  "applyFont",
  "applyFill",
  "applyBorder",
  "applyAlignment",
];
function styleLink(
  tag: SaxesTagNS,
  formats: Set<number>,
  counts: Map<string, number>,
) {
  attributes(tag, "numFmtId", "fontId", "fillId", "borderId", "xfId", ...flags);
  const attrs = tag.attributes;
  for (const name of flags)
    if (attrs[name]) index(bool.test(attrs[name].value));
  const num = integer(attrs.numFmtId?.value ?? "0");
  index([0, 2, 4, 9, 10].includes(num) || formats.has(num));
  for (const [field, group] of [
    ["fontId", "fonts"],
    ["fillId", "fills"],
    ["borderId", "borders"],
    ["xfId", "cellStyleXfs"],
  ]) {
    if (attrs[field])
      index(integer(attrs[field].value) < (counts.get(group) ?? 0));
  }
}

/** Validate the physical table behind cell style references. Applying an edit
 * to a cell with a dangling XF would leave its presentation ambiguous. */
export function styleCount(bytes: Uint8Array, profile: Vocabulary) {
  // Every permitted component is a singleton within its own parent.
  // Align font ordering with the SDK and the local writer in style-table.
  const sides =
    profile.dialect === "strict" ? ["start", "end"] : ["left", "right"];
  const components = new Map<string, string[]>([
    ["fonts/font", ["b", "i", "u", "sz", "color", "name"]],
    ["fills/fill", ["patternFill"]],
    ["fills/fill/patternFill", ["fgColor", "bgColor"]],
    ["borders/border", [...sides, "top", "bottom", "diagonal"]],
    ["cellXfs/xf", ["alignment"]],
  ]);
  const positions = new Map<string, number>();
  const counts = new Map<string, number>(),
    formats = new Set<number>();
  let section = -1,
    total = 0,
    declared: number | undefined,
    selected: Set<string>;
  let extension: OfficeShape | undefined;
  const office = officeOmissions(),
    metrics = officeNamespace + "2009/9/ac";
  changeXml(bytes, {
    open({ tag, path }, _edit, resolve) {
      const attrs = tag.attributes;
      if (extension) {
        index(
          extension.child(path.split("/").length, tag, Object.values(attrs)),
        );
        return;
      }
      index(tag.uri === profile.sheetNS);
      if (path === "styleSheet") {
        selected = optionalOffice(tag, [metrics], "package");
        checkAttributes(tag, [], "package", ignorable);
        return;
      }
      const relative = path.slice("styleSheet/".length);
      if (relative === tag.local) {
        const position = sections.indexOf(tag.local);
        index(position > section);
        section = position;
        if (relative === "extLst") {
          extension = officeShape(
            "styleSheet",
            profile.sheetNS,
            tag,
            Object.values(attrs),
            false,
            resolve,
          );
          index(extension);
          return;
        }
        checkAttributes(
          tag,
          ["count"],
          "package",
          (a) =>
            relative === "fonts" &&
            a.uri === metrics &&
            selected.has(metrics) &&
            a.local === "knownFonts" &&
            bool.test(a.value),
        );
        declared = attrs.count ? integer(attrs.count.value) : undefined;
        total = 0;
        return;
      }
      if (relative !== sections[section] + "/" + itemNames[section]) {
        const parent = relative.slice(0, relative.lastIndexOf("/"));
        const position = (components.get(parent) ?? ["color"]).indexOf(
          tag.local,
        );
        index(position > (positions.get(parent) ?? -1));
        positions.set(parent, position);
        component(relative, tag);
        return;
      }
      positions.clear();
      total++;
      index(total <= sectionLimits[section]);
      switch (tag.local) {
        case "numFmt": {
          attributes(tag, "numFmtId", "formatCode");
          const id = integer(attrs.numFmtId?.value);
          index(
            id >= 164 &&
              id <= 65535 &&
              !formats.has(id) &&
              numberFormats.some((code) => code === attrs.formatCode?.value),
          );
          formats.add(id);
          break;
        }
        case "xf":
          styleLink(tag, formats, counts);
          break;
        case "cellStyle":
          attributes(tag, "name", "xfId", "builtinId");
          index(
            attrs.name?.value === "Normal" &&
              attrs.builtinId?.value === "0" &&
              integer(attrs.xfId?.value) < (counts.get("cellStyleXfs") ?? 0),
          );
          break;
        default:
          attributes(tag);
      }
    },
    close({ tag, path }) {
      if (path === "styleSheet/extLst") {
        extension!.finish(office);
        index(office.styles === 1);
        extension = undefined;
      } else if (path === "styleSheet/" + tag.local) {
        index(total > 0 && (declared === undefined || total === declared));
        counts.set(tag.local, total);
      }
    },
  });
  const result = counts.get("cellXfs");
  index(result);
  return result;
}
