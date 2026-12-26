function developer(path: string, title: string, summary: string) {
  return { path, title, summary, audience: "developer" as const };
}

function task(
  path: string,
  title: string,
  summary: string,
  steps: string[],
  expected: string,
) {
  return { path, title, summary, steps, expected, audience: "task" as const };
}

/** The index, walkthroughs and production route generator share this catalog.
 * Keep paths stable when changing the task a link describes.
 */
export const examplesByRoute = {
  workspace: task(
    "/spreadsheet/",
    "Spreadsheet",
    "Edit a sales workbook, explore inventory or start a new blank workbook.",
    [
      "On the Sales sheet, click C2 once, type 4 and press Enter.",
      "Check the amount in E2 and the total in E10. Select E2 to see its formula.",
      "Select F2. The sheet shows 12.5% and the value bar shows 0.125. Choose Number format (123) → General in the toolbar and undo.",
      "Choose Inventory below the sheet to try another example. Choose File → New blank workbook to start your own list.",
    ],
    "E2 changes to $18.00 and the sales total rises from $90.00 to $99.00.",
  ),
  spreadsheet: task(
    "/demos/workbooks/",
    "Open an XLSX file",
    "Check the saved result of a formula in a sample workbook.",
    [
      "Choose Open formula sample and open the Orders sheet.",
      "Enter C2 in Go to cell and choose Go. Check the saved value.",
      "Click B2 once, type 8 and press Enter. Go back to C2.",
    ],
    "The saved result of 10 is now marked stale. Imported formulas stay read-only.",
  ),
  ranges: task(
    "/demos/ranges/",
    "Paste a range",
    "Update four inventory cells in a single edit.",
    [
      "Drag from B2 to C3 or click B2 and Shift-click C3.",
      "Choose Preview paste to review the sample stock numbers.",
      "Choose Confirm paste. Use Undo to restore the previous stock.",
    ],
    "The first two stock counts change to 31 and 18. Undo restores 24 and 16.",
  ),
  formulas: task(
    "/demos/formulas/",
    "Calculate a sales total",
    "Change the number of items sold and watch the formulas update.",
    [
      "Click C2 once in the sales sheet, type 4 and press Enter.",
      "Check the amount in E2 and the total in E6.",
    ],
    "E2 changes from 9 to 18. The total in E6 rises from 40.5 to 49.5.",
  ),
  formatting: task(
    "/demos/formatting/",
    "Format percentages",
    "Change how a number looks while keeping its value.",
    [
      "Select A2. Under Number format, choose General.",
      "Choose 0.0% to display a percentage again.",
    ],
    "A2 shows 12.5% and the stored number is still 0.125.",
  ),
  pivots: task(
    "/demos/pivots/",
    "Summarize sales with a pivot table",
    "Refresh totals by region and product after a sale.",
    [
      "Change Units in C2 to 4, then choose Save C2.",
      "Choose Refresh pivot in the sales summary.",
    ],
    "The grand total changes from $40.50 to $49.50.",
  ),
  filters: task(
    "/demos/filters/",
    "Filter inventory",
    "Find products by name and sort them by stock.",
    [
      "Open the filter beside Item, choose Contains, type tea and press Enter.",
      "Choose the Stock heading to sort the matching rows.",
    ],
    "Green tea comes first with 5 in stock, followed by Tea with 8.",
  ),
  table: developer(
    "/demos/data-grid/",
    "Data grid",
    "Sort and edit records by field.",
  ),
  strict: developer(
    "/demos/strict/",
    "Strict",
    "Validate typed fields and conversions.",
  ),
  collaboration: developer(
    "/demos/collaboration/",
    "Collaboration",
    "Edit a shared sales sheet and resolve conflicting changes.",
  ),
  presence: developer(
    "/demos/presence/",
    "Presence",
    "Share selections between two views.",
  ),
  embedding: developer(
    "/demos/embedding/",
    "Embedding",
    "Compare plain JavaScript, composed React and prebuilt React hosts.",
  ),
  presenter: developer(
    "/demos/presenter/",
    "Presenter",
    "Drive two renderers from one editor.",
  ),
  agents: developer(
    "/demos/agents/",
    "Agent tools",
    "Query records and review proposed edits.",
  ),
  bench: developer(
    "/demos/benchmarks/",
    "Benchmarks",
    "Run workloads and compare timings.",
  ),
};
export type Example = keyof typeof examplesByRoute;
export type Task = ReturnType<typeof task>;
export const routes = Object.keys(examplesByRoute) as Example[];
export function currentExample() {
  const path = location.pathname.replace(/\/?$/, "/");
  return routes.find((key) => examplesByRoute[key].path === path);
}

export const blankSteps = {
  steps: [
    "Click A1. Type Tea, press Enter, type Coffee and press Enter.",
    "Click A1 and press Shift+↓ to select A1 and A2. Copy with Ctrl+C or ⌘C.",
    "Click B1, paste with Ctrl+V or ⌘V and choose Confirm paste.",
    "Choose Undo and then Redo on the toolbar.",
  ],
  expected:
    "B1 contains Tea and B2 contains Coffee. Undo removes both copies together.",
};
