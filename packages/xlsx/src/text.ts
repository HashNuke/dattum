// Unicode mode matches unpaired surrogate code units, leaving astral pairs intact.
export const invalidUnicode = /[\ud800-\udfff\ufffe\uffff]/u;

/** Decode once, after joining the XML text events. Reprocessing an escaped
 * underscore would incorrectly decode the literal text that follows it. */
export function decodeText(text: string) {
  return text.replace(/_x([0-9a-f]{4})_/gi, (_, code) =>
    String.fromCharCode(parseInt(code, 16)),
  );
}

export function escapeXml(text: string) {
  if (text.length > 32767 || invalidUnicode.test(text))
    throw Error("Text outside XLSX limits");
  for (const ch of text)
    if (ch.charCodeAt(0) < 32 && !"\t\r\n".includes(ch))
      throw Error("Unsupported control character");
  return text
    .replace(/&/g, "&amp;")
    .replace(/</g, "&lt;")
    .replace(/>/g, "&gt;")
    .replace(/"/g, "&quot;")
    .replace(/\r/g, "&#13;")
    .replace(/\n/g, "&#10;")
    .replace(/\t/g, "&#9;");
}
export function encodeText(text: string) {
  // Quoting a literal escape prefix prevents Excel interpreting it as an encoded character.
  return escapeXml(text).replace(/_(?=x[0-9a-f]{4}_)/gi, "_x005F_");
}
