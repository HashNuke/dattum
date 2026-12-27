import { expect, it } from "vitest";
import { strToU8 } from "fflate";
import { changeXml, PreservationIssue } from "./src/preserve-xml.js";

it("applies two splices without changing BOM, prefixes, whitespace or lookalikes", () => {
  const header =
    '\ufeff<?xml version="1.0" encoding="UTF-8"?>\r\n<o:sheet xmlns:o="urn:orders">\r\n  ';
  const before =
    header +
    "<o:t><!--<o:v>5</o:v>-->☕ café 🎸 &amp; &lt;o:v&gt;5&lt;/o:v&gt;</o:t>\r\n";
  const after = "<o:blank/>\r\n</o:sheet>\r\n";
  const part = (n: string, m: string) =>
    strToU8(before + "<o:v >" + n + "</o:v>\r\n<o:v>" + m + "</o:v>" + after);
  const bytes = part("5", "101.50");
  let count = 0;
  const copy = changeXml(bytes, {
    close(node, edit) {
      if (node.path !== "sheet/v") return;
      expect(node.tag.uri).toBe("urn:orders");
      expect(edit.source.slice(node.content, node.close)).toBe(
        count ? "101.50" : "5",
      );
      edit.replace(node.content, node.close, count++ ? "1" : "10.75");
    },
  });
  expect(count).toBe(2);
  expect(copy).toEqual(part("10.75", "1"));
  expect(bytes).toEqual(part("5", "101.50"));
});
it("can remove a cache and insert a calculation request after an empty element", () => {
  const part = strToU8(
    "<root><c><f>A1*2</f><v>10</v></c><sheets />\r\n<last/></root>",
  );
  const changed = changeXml(part, {
    close(node, edit) {
      if (node.path === "root/c/v") edit.replace(node.start, node.end, "");
      if (node.path === "root/sheets")
        edit.replace(node.end, node.end, '<calcPr fullCalcOnLoad="1"/>');
    },
  });
  expect(changed).toEqual(
    strToU8(
      '<root><c><f>A1*2</f></c><sheets /><calcPr fullCalcOnLoad="1"/>\r\n<last/></root>',
    ),
  );
});
it("retains the input buffer for inspected and unchanged parts", () => {
  const bytes = strToU8("<r>\n<x/>\n<v>42</v></r>");
  const opened: string[] = [];
  expect(
    changeXml(bytes, {
      open(node) {
        opened.push(node.path);
      },
    }),
  ).toBe(bytes);
  expect(opened).toEqual(["r", "r/x", "r/v"]);
});
it.each([
  '<?xml version="1.0" encoding="UTF-16"?><r/>',
  '<?xml-stylesheet type="x" href="relative.css"?><r/>',
  "<r>unexpected text</r>",
  "<r/>broken tail",
])("refuses unsupported physical XML %s", (xml) => {
  expect(() => changeXml(strToU8(xml), {})).toThrow(PreservationIssue);
});
it("does not decode a bad UTF-8 byte into a replacement character", () => {
  const src = strToU8("<r><t>!</t></r>");
  src[6] = 0xff;
  expect(() => changeXml(src, {})).toThrow(PreservationIssue);
});
it("rejects overlapping or out-of-bounds splices before producing any bytes", () => {
  const src = strToU8("<root><v>1</v></root>");
  for (const [a, b] of [
    [-1, 2],
    [9, 9],
    [8, 11],
    [11, 10],
    [11, 1000],
  ]) {
    expect(() =>
      changeXml(src, {
        close(node, edit) {
          if (node.tag.local === "v") {
            edit.replace(9, 10, "42");
            edit.replace(a, b, "");
          }
        },
      }),
    ).toThrow(PreservationIssue);
  }
});
it("refuses a replacement that would split a non-BMP character", () => {
  const src = strToU8("<root><t>🐴</t></root>");
  expect(() =>
    changeXml(src, {
      close(node, edit) {
        if (node.path === "root/t")
          edit.replace(node.content, node.content + 1, "horse");
      },
    }),
  ).toThrow(PreservationIssue);
});

it("accounts for every edited and unchanged part in the same byte budget", () => {
  const plain = strToU8("<root/>");
  const original = strToU8("<t>A</t>");
  const expected = strToU8("<t>🫖 &amp; B</t>");
  const budget = { remaining: plain.length + expected.length };
  expect(changeXml(plain, { budget })).toBe(plain);
  expect(budget.remaining).toBe(expected.length);
  const result = changeXml(original, {
    budget,
    close(node, edit) {
      edit.replace(node.content, node.close, "🫖 &amp; B");
    },
  });
  expect(result).toEqual(expected);
  expect(budget.remaining).toBe(0);
  expect(() => changeXml(plain, { budget })).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
});

it.each(["part", "archive"])(
  "rejects repeated text as soon as the written prefix exceeds the %s limit",
  (kind) => {
    const item = "<t>a</t>";
    const source = strToU8("<r>" + item.repeat(40) + "</r>");
    const text = "&amp;".repeat(1024);
    const limit = strToU8("<r><t>" + text + "</t><t>" + text + "</t>").length;
    const budget = {
      remaining: kind === "part" ? limit * 2 : limit,
      partLimit: kind === "part" ? limit : limit * 2,
    };
    let attempts = 0;
    expect(() =>
      changeXml(source, {
        budget,
        close(node, edit) {
          if (node.path === "r/t") {
            attempts++;
            edit.replace(node.content, node.close, text);
          }
        },
      }),
    ).toThrow(expect.objectContaining({ code: "limit" }));
    expect(attempts).toBe(3);
  },
);

it("allows a later removal to offset earlier growth and charges the final unchanged tail", () => {
  const input = strToU8("<r><t>A</t><v>9999</v></r>");
  const expected = strToU8("<r><t>AAAA</t></r>");
  function write(remaining: number) {
    return changeXml(input, {
      budget: { remaining },
      close(node, edit) {
        if (node.path === "r/t") edit.replace(node.content, node.close, "AAAA");
        if (node.path === "r/v") edit.replace(node.start, node.end, "");
      },
    });
  }
  expect(write(expected.length)).toEqual(expected);
  expect(() => write(expected.length - 1)).toThrow(
    expect.objectContaining({ code: "limit" }),
  );
});
