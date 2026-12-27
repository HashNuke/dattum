import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it } from "vitest";
import { decodeXlsx } from "./src/import.js";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
);
function convert(encoding: string, kind: "be" | "le" | "utf8", bad = false) {
  const parts = unzipSync(source);
  for (const [name, value] of Object.entries(parts)) {
    const xml = strFromU8(value).replace(/^<\?xml.*?\?>\s*/, "");
    const declaration =
      '<?xml version="1.0"' +
      (encoding ? ' encoding="' + encoding + '"' : "") +
      "?>";
    let text = declaration + xml;
    if (text.includes("Coffee")) {
      const i = text.indexOf("Coffee");
      text =
        declaration +
        " ".repeat(32766 - i) +
        xml.replace("Coffee", "🌿Café 東京");
    }
    if (kind === "utf8") parts[name] = strToU8("\ufeff" + text);
    else {
      const bytes = Buffer.from("\ufeff" + text, "utf16le");
      parts[name] = kind === "le" ? bytes : bytes.swap16();
      if (bad) parts[name] = parts[name].slice(0, -1);
    }
  }
  return zipSync(parts);
}
it.each([
  ["le", "UTF-16"],
  ["be", "utf-16"],
  ["be", ""],
  ["utf8", "UTF-8"],
] as const)(
  "decodes all parts including surrogate pairs at chunk boundaries in %s with %s",
  async (kind, encoding) => {
    const data = await decodeXlsx(convert(encoding, kind));
    expect(data.dialect).toBe("strict");
    expect(JSON.stringify(data.workbook)).toContain("🌿Café 東京");
  },
);
it.each([
  ["le", "UTF-8", "corrupt"],
  ["utf8", "UTF-16", "corrupt"],
  ["utf8", "windows-1252", "unsupported"],
  ["be", "utf-16be", "unsupported"],
] as const)(
  "rejects an incompatible %s declaration of %s",
  async (kind, encoding, code) => {
    await expect(decodeXlsx(convert(encoding, kind))).rejects.toMatchObject({
      code,
    });
  },
);
it("fails on a truncated code unit", async () => {
  await expect(decodeXlsx(convert("UTF-16", "le", true))).rejects.toThrow();
});

it.each([0, 65536])(
  "diagnoses unsupported encoding before decoding Latin-1 text at padding %i",
  async (length) => {
    const parts = unzipSync(source);
    parts["xl/sharedStrings.xml"] = Buffer.from(
      '<?xml version="1.0" encoding="ISO-8859-1"?>' +
        " ".repeat(length) +
        strFromU8(parts["xl/sharedStrings.xml"]).replace("Coffee", "Café"),
      "latin1",
    );
    await expect(
      decodeXlsx(zipSync(parts, { level: 0 })),
    ).rejects.toMatchObject({ code: "unsupported" });
  },
);
