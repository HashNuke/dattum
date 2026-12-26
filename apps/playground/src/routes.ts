/** Shared by the contents list, browser navigation and static build. */
export const examplesByRoute = {
  blank: [
    "/spreadsheet/",
    "Blank spreadsheet",
    "Start with an empty sheet. Edit cells, paste a range and undo changes.",
  ],
  spreadsheet: [
    "/demos/workbooks/",
    "Open an XLSX file",
    "Inspect sample data or open a local XLSX file.",
  ],
  ranges: ["/demos/ranges/", "Ranges", "Select, copy and paste across cells."],
  formulas: [
    "/demos/formulas/",
    "Formulas",
    "Calculate values and trace dependencies.",
  ],
  formatting: [
    "/demos/formatting/",
    "Formatting",
    "Try number formats, styles and rules.",
  ],
  pivots: [
    "/demos/pivots/",
    "Pivots",
    "Edit a sales table and compare totals.",
  ],
  filters: [
    "/demos/filters/",
    "Column filters",
    "Filter inventory from headers or a sidebar.",
  ],
  table: ["/demos/data-grid/", "Data grid", "Sort and edit records by field."],
  strict: [
    "/demos/strict/",
    "Strict",
    "Validate typed fields and conversions.",
  ],
  collaboration: [
    "/demos/collaboration/",
    "Collaboration",
    "Edit a shared sales sheet and resolve conflicting changes.",
  ],
  presence: [
    "/demos/presence/",
    "Presence",
    "Share selections between two views.",
  ],
  embedding: [
    "/demos/embedding/",
    "Embedding",
    "Compare plain JavaScript, composed React and prebuilt React hosts.",
  ],
  presenter: [
    "/demos/presenter/",
    "Presenter",
    "Drive two renderers from one editor.",
  ],
  agents: [
    "/demos/agents/",
    "Agent tools",
    "Query records and review proposed edits.",
  ],
  bench: [
    "/demos/benchmarks/",
    "Benchmarks",
    "Run workloads and compare timings.",
  ],
} as const;
export type Example = keyof typeof examplesByRoute;
export const routes = Object.keys(examplesByRoute) as Example[];
export function currentExample() {
  const path = location.pathname.replace(/\/?$/, "/");
  return routes.find((key) => examplesByRoute[key][0] === path);
}
