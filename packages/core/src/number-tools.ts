import type {
  MenuChoiceCommand,
  MenuCommand,
  MenuContext,
  MenuGroup,
} from "./menus.js";
import { checkCode, numberFormats, type NumberFormatCode } from "./numbers.js";
import { styleBlocks } from "./ribbon.js";
import { numberFormatAt } from "./styles.js";
import type { WorkbookPresenter } from "./workbook-presenter.js";

const labels: Record<NumberFormatCode, string> = {
  General: "General",
  "0.00": "Number",
  "#,##0.00": "Grouped number",
  "0%": "Percentage (0%)",
  "0.0%": "Percentage (0.0%)",
  "0.00%": "Percentage (0.00%)",
  '"$"#,##0.00': "Currency (USD)",
  "yyyy-mm-dd": "Date",
  "hh:mm:ss": "Time",
};

/**
 * Compose a Number group and commands into any Home layout. The list
 * reflects numeric codes across the selection, independent of visual styles.
 * Changing the format never rewrites stored values. General clears the code.
 */
export function numberTools(): {
  group: MenuGroup;
  commands: readonly (MenuCommand | MenuChoiceCommand)[];
} {
  type Snapshot = MenuContext["snapshot"];
  const cache = new WeakMap<Snapshot, NumberFormatCode | "mixed" | undefined>();
  function current({ snapshot }: MenuContext) {
    if (!cache.has(snapshot)) {
      const blocks = styleBlocks(snapshot, "code", numberFormatAt);
      const first = blocks?.[0]?.value;
      cache.set(
        snapshot,
        blocks?.some((b) => b.value !== first) ? "mixed" : first,
      );
    }
    return cache.get(snapshot);
  }
  const enabled = (ctx: MenuContext) => current(ctx) !== undefined;
  function set(
    { presenter, snapshot }: MenuContext & { presenter: WorkbookPresenter },
    code: string,
  ) {
    checkCode(code);
    presenter.formatSelection(snapshot, [
      { ...snapshot.formatRange, sheetId: snapshot.sheetId, code },
    ]);
  }
  const quick = (
    id: string,
    label: string,
    code: NumberFormatCode,
  ): MenuCommand => ({
    id,
    label,
    enabled,
    run: (ctx) => set(ctx, code),
  });
  const commands = [
    {
      id: "numberFormat",
      label: "Number format",
      enabled,
      choices: numberFormats.map((key) => ({ key, label: labels[key] })),
      current,
      choose: (ctx) => set(ctx, ctx.choice),
    } satisfies MenuChoiceCommand,
    quick("currency", "Currency", '"$"#,##0.00'),
    quick("percent", "Percent style", "0.0%"),
    quick("groupDigits", "Comma style", "#,##0.00"),
  ];
  return {
    group: { label: "Number", items: commands.map((cmd) => cmd.id) },
    commands,
  };
}
