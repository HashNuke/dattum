import assert from "node:assert/strict";
import { strFromU8, unzipSync } from "fflate";
import { checkWriterDialect } from "./writer-contract.js";

/** Inspect the new archive independently of the Dattum reader. Sheet, part
 * and relationship numbers are physical order, including both hidden tabs.
 * These source values double to 6, 10, 14 and 22 after recalculation. */
export function checkHiddenOutput(
  bytes: Uint8Array,
  dialect: "strict" | "transitional",
  active: 1 | 3,
  mode: "data-only" | "formatted",
) {
  checkWriterDialect(bytes, dialect);
  const files = unzipSync(bytes);
  assert.equal("xl/styles.xml" in files, mode === "formatted");
  const xml = (name: string) => strFromU8(files["xl/" + name]);
  const book = xml("workbook.xml"),
    links = xml("_rels/workbook.xml.rels");
  assert(
    book.includes('<workbookView firstSheet="1" activeTab="' + active + '"/>'),
  );
  assert(book.includes('<calcPr fullCalcOnLoad="1"/>'));
  const tags = book.match(/<sheet [^>]+>/g) ?? [];
  assert.equal(tags.length, 4);
  const positions = [
    ["Rates", "hidden", 3],
    ["Orders", "visible", 5],
    ["Internal", "veryHidden", 7],
    ["Catalog", "visible", 11],
  ] as const;
  const paths = Object.keys(files).filter((name) =>
    name.startsWith("xl/worksheets/"),
  );
  assert.equal(paths.length, 4);
  for (const [i, [name, state, value]] of positions.entries()) {
    const tag: string = tags[i],
      id = i + 1;
    const rel = "r" + id,
      path = "worksheets/sheet" + id + ".xml";
    assert(tag.includes('name="' + name + '"'));
    assert(tag.includes('sheetId="' + id + '"'));
    assert(tag.includes('r:id="' + rel + '"'));
    assert.equal(tag.match(/state="([^"]+)"/)?.[1] ?? "visible", state);
    const link = (links.match(/<Relationship [^>]+>/g) ?? []).find((entry) =>
      entry.includes('Id="' + rel + '"'),
    );
    assert(link?.includes('Target="' + path + '"'));
    const sheet = xml(path);
    assert.equal(
      sheet.match(/tabSelected=/g)?.length ?? 0,
      i === active ? 1 : 0,
    );
    if (i === active)
      assert(sheet.includes('<sheetView workbookViewId="0" tabSelected="1"/>'));
    assert(
      sheet.includes(
        '<c r="A2" t="inlineStr"><is><t>' + name + "</t></is></c>",
      ),
    );
    assert(sheet.includes('<c r="B2"><v>' + value + "</v></c>"));
    assert(sheet.includes('<c r="C2"><f>B2*2</f></c>'));
    assert(sheet.includes('<c r="D2" t="b"><v>1</v></c>'));
    assert(!sheet.includes("98765"));
  }
}
