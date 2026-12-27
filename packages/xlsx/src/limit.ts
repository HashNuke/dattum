/** Maximum compressed input in bytes, available for file picker checks before allocation. */
export const inputLimit = 32 * 1024 * 1024;
/** Upper bounds on expanded bytes when reading or preparing edited parts. */
export const expandedPartLimit = 96 * 1024 * 1024;
export const expandedBookLimit = 128 * 1024 * 1024;

/** Maximum number of populated cells and maximum number of shared string items. */
export const cellLimit = 1_000_000;

/** Maximum decoded string content per workbook, in UTF-16 code units. */
export const expandedTextLimit = 32 * 1024 * 1024;

/** Maximum source data cells in a native XLSX PivotTable, excluding headers.
 * For a five-column table this permits 10,000 data rows. Worksheet analysis
 * without file export has separate performance limits. */
export const pivotSourceCellLimit = 50_000;
