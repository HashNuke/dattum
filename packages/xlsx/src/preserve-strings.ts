import {
  checkAttributes,
  indexNumber,
  whitespace,
} from "./preserve-attributes.js";
import {
  changeXml,
  replaceAttribute,
  requireProfile,
  type EditBudget,
} from "./preserve-xml.js";
import { planSharedStrings } from "./shared-plan.js";
import { decodeText, encodeText } from "./text.js";
import type { Vocabulary } from "./vocabulary.js";

/** Only physical shared string cells contribute to this table. References
 * can repeat across sheets. Desired labels follow first use in sheet order. */
export type SharedLabels = {
  source: ReadonlyMap<number, string>;
  wanted: ReadonlySet<string>;
  references: number;
};

function check(ok: unknown): asserts ok {
  requireProfile(ok, "package");
}

/** Count plain items for ordinary edits. Reconcile all uses and rewrite the
 * table only when a shared label changed. Never allocate from XML counters. */
export function stringTable(
  bytes: Uint8Array,
  profile: Vocabulary,
  use?: SharedLabels,
  budget?: EditBudget,
) {
  let count = 0,
    stated: number | undefined,
    unique: number | undefined,
    hasText = false;
  let value = "",
    start = 0,
    from = 0,
    to = 0,
    positions: Map<string, number> | undefined;
  const items: { start: number; from: number; to: number; end: number }[] = [];
  const labels: string[] = [];
  const output = changeXml(bytes, {
    budget,
    open(node) {
      const { tag, path } = node;
      check(tag.uri === profile.sheetNS);
      switch (path) {
        case "sst":
          checkAttributes(tag, ["count", "uniqueCount"], "package");
          if (tag.attributes.count)
            stated = indexNumber(tag.attributes.count.value);
          if (tag.attributes.uniqueCount)
            unique = indexNumber(tag.attributes.uniqueCount.value);
          break;
        case "sst/si":
          checkAttributes(tag, [], "package");
          hasText = false;
          start = node.start;
          break;
        case "sst/si/t":
          check(!hasText);
          hasText = true;
          checkAttributes(tag, [], "package", whitespace);
          value = "";
          break;
        default:
          check(false);
      }
    },
    text(node, text) {
      if (use && node.path === "sst/si/t") value += text;
    },
    close(node, edit) {
      if (node.path === "sst/si/t") {
        from = node.content;
        to = node.close;
      }
      if (node.path === "sst/si") {
        check(hasText);
        if (use) {
          // A dropped item must never take comments or CDATA with it.
          const decoded = use.source.get(count);
          check(
            decoded &&
              decoded === decodeText(value) &&
              !edit.source.slice(start, node.end).includes("<!"),
          );
          labels.push(decoded);
          items.push({ start, from, to, end: node.end });
        }
        count++;
      }
      if (node.path !== "sst") return;
      // ECMA-376 §18.4.9 pairs both optional counters. MS-OI29500
      // §2.1.676 imposes signed 32-bit upper bounds on the two values.
      check(
        (unique === undefined && stated === undefined) ||
          (unique === count &&
            stated !== undefined &&
            stated >= count &&
            stated <= 2147483647),
      );
      if (!use) return;
      check(
        count === use.source.size &&
          (stated === undefined || stated === use.references) &&
          use.wanted.size <= use.references,
      );
      const plan = planSharedStrings(labels, use.wanted);
      positions = plan.positions;
      if (unique !== undefined && unique !== plan.slots.length)
        replaceAttribute(edit, node, "uniqueCount", String(plan.slots.length));
      const prefix = node.tag.prefix ? node.tag.prefix + ":" : "";
      for (const [i, entry] of plan.slots.entries()) {
        if (entry === i) continue;
        const slot = items[i];
        if (typeof entry === "number") {
          const old = items[entry];
          edit.replace(
            slot.start,
            slot.end,
            edit.source.slice(old.start, old.end),
          );
        } else if (slot) edit.replace(slot.from, slot.to, encodeText(entry));
        else {
          const si = prefix + "si",
            t = prefix + "t";
          edit.replace(
            node.close,
            node.close,
            "<" +
              si +
              "><" +
              t +
              ">" +
              encodeText(entry) +
              "</" +
              t +
              "></" +
              si +
              ">",
          );
        }
      }
      for (let i = plan.slots.length; i < count; i++)
        edit.replace(items[i].start, items[i].end, "");
    },
  });
  return { count, bytes: output, positions, counted: unique !== undefined };
}
