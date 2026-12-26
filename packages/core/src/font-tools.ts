import { fontSizes, fontFamilies, type CellAppearance } from "./appearance.js";
import type { MenuChoice, MenuChoiceCommand } from "./menus.js";
import { applyAttribute, areas, homeRibbon } from "./ribbon.js";

function attribute<K extends "fontSize" | "fontFamily" | "color" | "fill">(
  id: string,
  label: string,
  key: K,
  reset: string,
  entries: readonly MenuChoice[],
): MenuChoiceCommand {
  return {
    id,
    label,
    choices: [{ key: "reset", label: reset }, ...entries],
    enabled: ({ snapshot }) => !!areas(snapshot),
    current({ snapshot }) {
      const blocks = areas(snapshot);
      if (!blocks) return;
      const read = (style?: CellAppearance) => {
        const value = style?.[key];
        if (value === undefined) return;
        return key === "fill" || key === "color"
          ? String(value).toUpperCase()
          : String(value);
      };
      const value = read(blocks[0]?.appearance);
      if (blocks.some((b) => read(b.appearance) !== value)) return "mixed";
      return value === undefined || entries.some((entry) => entry.key === value)
        ? value
        : "custom";
    },
    choose({ presenter, snapshot, choice }) {
      // The registry has already matched the key against the captured options.
      const value =
        choice === "reset"
          ? undefined
          : key === "fontSize"
            ? Number(choice)
            : choice;
      applyAttribute(presenter, snapshot, key, value as CellAppearance[K]);
    },
  };
}

/**
 * Home groups with font family, point size and two color palettes. Spread the
 * commands and groups into a custom configuration to add your own controls.
 * A reset removes just one attribute. The smaller built-in Home stays available
 * via `{ribbon:true}`. The host supplies the same configuration to DOM and React.
 * @example
 * ```ts
 * const menus = fontTools();
 * // mountWorksheet(host, { presenter, rows: 20, columns: 8, menus })
 * ```
 */
export function fontTools() {
  const colors = [
    ["#000000", "Black"],
    ["#FFFFFF", "White"],
    ["#536173", "Slate"],
    ["#143975", "Navy"],
    ["#25549F", "Blue"],
    ["#E4EEFF", "Sky"],
    ["#18804B", "Green"],
    ["#D8F3DE", "Mint"],
    ["#FFF2A8", "Yellow"],
    ["#DE731D", "Orange"],
    ["#BB2633", "Red"],
    ["#FCE0E3", "Rose"],
    ["#7448A6", "Purple"],
  ].map(([key, label]) => ({ key, label, swatch: key }));
  return {
    ribbon: homeRibbon.map((group, i) =>
      i === 1
        ? {
            label: group.label,
            items: [
              "fontFamily",
              "fontSize",
              "bold",
              "italic",
              "underline",
              "border",
              "fill",
              "fillColor",
              "fontColor",
              "textColor",
            ],
          }
        : group,
    ),
    commands: [
      attribute(
        "fontFamily",
        "Font",
        "fontFamily",
        "Default font",
        fontFamilies.map((key) => ({ key, label: key })),
      ),
      attribute(
        "fontSize",
        "Size",
        "fontSize",
        "Default size",
        fontSizes.map((size) => ({ key: String(size), label: String(size) })),
      ),
      attribute("fillColor", "Fill color", "fill", "No fill", colors),
      attribute("textColor", "Text color", "color", "Automatic", colors),
    ],
  };
}
