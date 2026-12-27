/** The application-specific vocabularies vary across OOXML dialects.
 * Package relationship and content-type namespaces remain independent. */
export const sheetNS =
  "http://schemas.openxmlformats.org/spreadsheetml/2006/main";
export const relNS =
  "http://schemas.openxmlformats.org/officeDocument/2006/relationships";
export const transitional = Object.freeze({
  dialect: "transitional",
  sheetNS,
  relNS,
} as const);
export const strict = Object.freeze({
  dialect: "strict",
  sheetNS: "http://purl.oclc.org/ooxml/spreadsheetml/main",
  relNS: "http://purl.oclc.org/ooxml/officeDocument/relationships",
} as const);
export type Vocabulary = typeof transitional | typeof strict;
