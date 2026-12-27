import {
  address,
  storedCells,
  type StoredCell,
  type Worksheet,
} from "@dattum/core";
import type { LiteralEdit } from "./preserve-changes.js";
import { encodeText, decodeText } from "./text.js";
import { safeFormula } from "./formula.js";
import { officeAttribute } from "./office-metadata.js";
import {
  checkAttributes,
  officeNamespace,
  optionalOffice,
  identifier,
  ignorable,
  whitespace,
} from "./preserve-attributes.js";
import { changeXml, requireProfile, type EditBudget } from "./preserve-xml.js";
import type { Vocabulary } from "./vocabulary.js";
import { preservedDimension } from "./preserve-dimension.js";
import { tabIndex } from "./opening.js";

const sheet = "worksheet",
  data = sheet + "/sheetData",
  line = data + "/row",
  cell = line + "/c";
const names = [
  officeNamespace + "2009/9/ac",
  officeNamespace + "2014/revision",
];
const literalNumber = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:[Ee][+-]?\d+)?$/;
function check(value: unknown): asserts value {
  requireProfile(value, "worksheet");
}
function plainNumber(text: string) {
  check(literalNumber.test(text) && Number.isFinite(Number(text)));
  return Number(text);
}

/** Run only after a normal decode. Correlate each physical cell with its
 * row-major source record. A different, skipped or promoted cell cannot
 * be selected for an edit. Remove every numeric formula cache, even when
 * all changed literals belong to a different sheet. */
export function preserveSheet(
  indexes: {
    styles: number;
    strings: number;
    budget?: EditBudget;
    /** A read-only pass records the storage of each text cell in source order. */
    observe?: (index: number | undefined, value: string, next?: string) => void;
    /** Final shared indices. Unedited cells may still need a physical repair. */
    positions?: ReadonlyMap<string, number>;
  },
  bytes: Uint8Array,
  profile: Vocabulary,
  source: Worksheet,
  edits?: ReadonlyMap<string, LiteralEdit>,
) {
  const stored = storedCells(source);
  // One container with exactly one view of the first workbook window.
  let views = 0;
  let dimension: ReturnType<typeof preservedDimension> | undefined;
  let rows = false,
    metrics = false,
    identifiers = false;
  let row = 0,
    type = "",
    ref = "",
    stage: "start" | "formula" | "value" | "inline" = "start";
  let current: StoredCell;
  let inline = "";
  let selected: Set<string>;
  const observe = indexes.observe;
  let reindexed = 0,
    changed = 0,
    formulas = 0,
    caches = 0;
  const output = changeXml(bytes, {
    budget: indexes.budget,
    open({ tag, path }) {
      check(tag.uri === profile.sheetNS);
      const attrs = tag.attributes;
      switch (path) {
        case sheet:
          selected = optionalOffice(tag, names, "worksheet");
          checkAttributes(tag, [], "worksheet", (a) => {
            if (ignorable(a)) return true;
            if (
              !selected.has(a.uri) ||
              !officeAttribute("", "worksheet", a) ||
              !identifier.test(a.value)
            )
              return false;
            identifiers = true;
            return true;
          });
          break;
        case sheet + "/dimension":
          check(!dimension && !views && !metrics && !rows);
          break;
        case sheet + "/sheetViews":
          check(!views && !metrics && !rows);
          checkAttributes(tag, [], "worksheet");
          views++;
          break;
        case sheet + "/sheetViews/sheetView":
          checkAttributes(tag, ["workbookViewId", "tabSelected"], "worksheet");
          check(views === 1 && tabIndex(attrs.workbookViewId?.value) === 0);
          check(
            !attrs.tabSelected ||
              /^(?:0|1|false|true)$/.test(attrs.tabSelected.value),
          );
          views++;
          break;
        case sheet + "/sheetFormatPr":
          check(!metrics && !rows);
          metrics = true;
          checkAttributes(
            tag,
            ["defaultRowHeight"],
            "worksheet",
            (a) =>
              selected.has(a.uri) &&
              officeAttribute(sheet, tag.local, a) &&
              plainNumber(a.value) >= 0,
          );
          check(plainNumber(attrs.defaultRowHeight?.value ?? "") >= 0);
          break;
        case data:
          check(!rows);
          rows = true;
          checkAttributes(tag, [], "worksheet");
          break;
        case line: {
          checkAttributes(
            tag,
            ["r", "ht", "customHeight"],
            "worksheet",
            (a) =>
              selected.has(a.uri) &&
              officeAttribute(data, tag.local, a) &&
              plainNumber(a.value) >= 0,
          );
          check(/^[0-9]{1,7}$/.test(attrs.r?.value ?? ""));
          const n = Number(attrs.r.value);
          check(Number.isInteger(n) && n > row && n <= 1048576);
          row = n;
          if (attrs.ht) check(plainNumber(attrs.ht.value) >= 0);
          if (attrs.customHeight)
            check(/^(?:0|1|false|true)$/.test(attrs.customHeight.value));
          break;
        }
        case cell: {
          checkAttributes(tag, ["r", "s", "t"], "worksheet");
          const next = stored.next();
          check(!next.done);
          current = next.value;
          ref = attrs.r?.value;
          check(current.row + 1 === row && ref === address(current));
          dimension?.record(current);
          if (attrs.s)
            check(
              /^\d{1,10}$/.test(attrs.s.value) &&
                Number(attrs.s.value) < indexes.styles,
            );
          type = attrs.t?.value ?? "n";
          stage = "start";
          break;
        }
        case cell + "/f":
          checkAttributes(tag, ["t"], "formula");
          requireProfile(
            stage === "start" &&
              type === "n" &&
              (!attrs.t || attrs.t.value === "normal"),
            "formula",
          );
          break;
        case cell + "/v":
          checkAttributes(tag, [], "worksheet");
          check(
            (stage === "start" || stage === "formula") && type !== "inlineStr",
          );
          break;
        case cell + "/is":
          checkAttributes(tag, [], "worksheet");
          check(stage === "start" && type === "inlineStr");
          break;
        case cell + "/is/t":
          checkAttributes(tag, [], "worksheet", whitespace);
          check(stage === "start" && typeof current.value === "string");
          stage = "inline";
          inline = "";
          break;
        default:
          check(false);
      }
    },
    text(node, value) {
      if (node.path === cell + "/is/t" && edits?.has(ref)) inline += value;
    },
    close(node, edit) {
      switch (node.path) {
        case sheet + "/dimension":
          dimension = preservedDimension(node, edit);
          break;
        case cell + "/is/t": {
          const change = edits?.get(ref);
          if (observe && typeof current.value === "string")
            observe(undefined, current.value);
          if (change === undefined) break;
          // Even a plain projected string may have hidden comments or CDATA.
          // Replacing that span would also delete the original markup.
          check(
            typeof change === "string" &&
              !node.tag.isSelfClosing &&
              inline.length > 0 &&
              !edit.source.slice(node.content, node.close).includes("<") &&
              decodeText(inline) === current.value,
          );
          if (!observe)
            edit.replace(node.content, node.close, encodeText(change));
          changed++;
          break;
        }
        case cell + "/f": {
          const value = current.value;
          requireProfile(
            typeof value === "object" &&
              "formula" in value &&
              safeFormula(value.formula) &&
              edit.source.slice(node.content, node.close) === value.formula,
            "formula",
          );
          formulas++;
          stage = "formula";
          break;
        }
        case cell + "/v": {
          const raw = edit.source.slice(node.content, node.close),
            value = current.value;
          if (stage === "formula") {
            requireProfile(
              typeof value === "object" &&
                "formula" in value &&
                typeof value.cached === "number" &&
                plainNumber(raw) === value.cached,
              "formula",
            );
            if (!observe) edit.replace(node.start, node.end, "");
            caches++;
          } else {
            if (type === "n") check(plainNumber(raw) === value);
            else if (type === "b")
              check(
                (raw === "0" && value === false) ||
                  (raw === "1" && value === true),
              );
            const change = edits?.get(ref);
            if (type !== "n" && type !== "b") {
              check(
                type === "s" &&
                  /^\d{1,10}$/.test(raw) &&
                  Number(raw) < indexes.strings &&
                  typeof value === "string" &&
                  (change === undefined || typeof change === "string"),
              );
              observe?.(Number(raw), value, change);
              if (indexes.positions) {
                const slot = indexes.positions.get(change ?? value);
                check(slot !== undefined);
                if (slot !== Number(raw)) {
                  edit.replace(node.content, node.close, String(slot));
                  reindexed++;
                }
              } else requireProfile(observe || change === undefined, "edit");
              if (change !== undefined) changed++;
            } else if (change !== undefined) {
              check(
                (type === "b" && typeof change === "boolean") ||
                  (type === "n" && Number.isFinite(change)),
              );
              if (!observe)
                edit.replace(
                  node.content,
                  node.close,
                  typeof change === "boolean"
                    ? String(Number(change))
                    : String(change),
                );
              changed++;
            }
          }
          stage = "value";
          break;
        }
        case cell + "/is":
          check(stage === "inline");
          break;
        case cell:
          check(stage !== "start");
          if (stage === "formula") {
            const value = current.value;
            requireProfile(
              typeof value === "object" &&
                "formula" in value &&
                value.cached === undefined,
              "formula",
            );
          }
          break;
      }
    },
  });
  check(
    views !== 1 && rows && stored.next().done && changed === (edits?.size ?? 0),
  );
  return {
    bytes: output,
    dimension: dimension?.finish(),
    formulas,
    caches,
    identifiers,
    reindexed,
    hasView: views === 2,
  };
}
