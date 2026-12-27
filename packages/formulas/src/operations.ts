/** Low-level operations for workbook adapters. Use the root entry point for calculation. */
export { resolve, transformReference, type Area } from "./references.js";
export { dynamicCalls } from "./expression.js";
export { parseReference } from "./formula-tokens.js";
export { checkPosition, copyValue } from "./values.js";
