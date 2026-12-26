import { fontSizes, fontFamilies, type CellAppearance } from "./appearance.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";
import type {
  MenuCommand,
  MenuChoice,
  MenuChoiceCommand,
  MenuGroup,
} from "./menus.js";
import { applyAttribute, areas, homeRibbon } from "./ribbon.js";

function attribute<K extends "fontSize" | "fontFamily" | "color" | "fill">(
  id: string,
  label: string,
  key: K,
  reset: string,
  entries: readonly MenuChoice[],
  repeat = false,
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
      const value = read(blocks[0]?.value);
      if (blocks.some((b) => read(b.value) !== value)) return "mixed";
      if (value === undefined) return repeat ? "reset" : undefined;
      return entries.some((entry) => entry.key === value) ? value : "custom";
    },
    choose({ presenter, snapshot, choice }) {
      // A host can spread this descriptor and supply additional menu items.
      // Check the built-in palette before changing any workbook data.
      const picked = entries.find((entry) => entry.key === choice);
      if (repeat && choice !== "reset" && !picked)
        throw Error("Unknown formatting choice");
      const remember =
        repeat && picked && (key === "color" || key === "fill")
          ? memory(presenter).prepare(key, picked.label, choice)
          : undefined;
      const value =
        choice === "reset"
          ? undefined
          : key === "fontSize"
            ? Number(choice)
            : choice;
      applyAttribute(presenter, snapshot, key, value as CellAppearance[K]);
      // A failed command or reset leaves the previous paint ready for reuse.
      remember?.();
    },
  };
}

type Paint = Readonly<{ label: string; swatch: string }>;
type Paints = Readonly<{ color: Paint; fill: Paint }>;

const stores = new WeakMap<
  WorkbookPresenter,
  ReturnType<typeof createPaints>
>();
function createPaints() {
  let paints: Paints = Object.freeze({
    color: Object.freeze({ label: "Red", swatch: "#BB2633" }),
    fill: Object.freeze({ label: "Yellow", swatch: "#FFF2A8" }),
  });
  const listeners = new Set<() => void>();
  const accepted = { fill: 0, color: 0 };
  return {
    reader: Object.freeze({
      /** The two colors ready to apply, independent of the selection. */
      getSnapshot: () => paints,
      /** Subscribe to explicit paint changes. Call the returned function on unmount. */
      subscribe(listener: () => void) {
        listeners.add(listener);
        return () => {
          listeners.delete(listener);
        };
      },
    }),
    prepare(key: keyof Paints, label: string, swatch: string) {
      // Publishing the format may let a second surface make a newer choice.
      // A nested rejection doesn't supersede the original successful paint.
      const version = accepted[key];
      return () => {
        if (accepted[key] !== version) return;
        accepted[key]++;
        if (paints[key].swatch === swatch) return;
        paints = Object.freeze({
          ...paints,
          [key]: Object.freeze({ label, swatch }),
        });
        for (const listener of [...listeners]) {
          if (!listeners.has(listener)) continue;
          try {
            listener();
          } catch (error) {
            console.error("Paint subscription failed", error);
          }
        }
      };
    },
  };
}

function memory(p: WorkbookPresenter) {
  let store = stores.get(p);
  if (!store) stores.set(p, (store = createPaints()));
  return store;
}

/**
 * Read the last successful text and fill color choices made with
 * `fontTools({ repeatColors: true })` on this presenter. Initially Red and
 * Yellow. Undo, resets and navigation leave the remembered colors alone.
 * Use the menu's `current` value to inspect the actual selection.
 * @example
 * ```ts
 * const colors = paintColors(presenter);
 * const stop = colors.subscribe(() => render(colors.getSnapshot()));
 * // Call stop() on unmount.
 * ```
 */
export function paintColors(presenter: WorkbookPresenter) {
  return memory(presenter).reader;
}

function applyPaint(id: string, label: string, key: keyof Paints): MenuCommand {
  return {
    id,
    label,
    enabled: ({ snapshot }) => !!areas(snapshot),
    run({ presenter, snapshot }) {
      const value = paintColors(presenter).getSnapshot()[key].swatch;
      if (
        areas(snapshot)?.every(
          (block) => block.value?.[key]?.toUpperCase() === value,
        )
      )
        return;
      applyAttribute(presenter, snapshot, key, value);
    },
  };
}

/**
 * Home groups with font family, point size and two color palettes. Spread the
 * commands and groups into a custom configuration to add your own controls.
 * A reset removes just one attribute. The smaller built-in Home stays available
 * via `{ribbon:true}`. The host supplies the same configuration to DOM and React.
 * Pass `repeatColors: true` to replace the fixed Red and Yellow toggles with
 * `applyTextColor` and `applyFill`. Each repeats the last explicit palette
 * choice on that presenter. The palette reports "reset" for unstyled cells.
 * @example
 * ```ts
 * const menus = fontTools();
 * // mountWorksheet(host, { presenter, rows: 20, columns: 8, menus })
 * ```
 */
export function fontTools(options: { repeatColors?: boolean }): {
  ribbon: MenuGroup[];
  commands: (MenuChoiceCommand | MenuCommand)[];
};
/** Return palettes with the standard Yellow fill and Red text toggles. */
export function fontTools(): {
  ribbon: MenuGroup[];
  commands: MenuChoiceCommand[];
};
export function fontTools({
  repeatColors = false,
}: { repeatColors?: boolean } = {}) {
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
  ].map(([key, label]) => Object.freeze({ key, label, swatch: key }));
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
              ...(repeatColors
                ? [
                    "applyTextColor",
                    "textColor",
                    "applyFill",
                    "fillColor",
                    "border",
                  ]
                : ["border", "fill", "fillColor", "fontColor", "textColor"]),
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
      attribute(
        "fillColor",
        "Fill color",
        "fill",
        "No fill",
        colors,
        repeatColors,
      ),
      attribute(
        "textColor",
        "Text color",
        "color",
        "Automatic",
        colors,
        repeatColors,
      ),
      ...(repeatColors
        ? [
            applyPaint("applyFill", "Apply fill color", "fill"),
            applyPaint("applyTextColor", "Apply text color", "color"),
          ]
        : []),
    ],
  };
}
