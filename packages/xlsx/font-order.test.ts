// @vitest-environment jsdom
import { expect, it } from "vitest";
import { strFromU8, unzipSync } from "fflate";
import { createWorkbook, type CellAppearance } from "@dattam/core";
import { encodeXlsx } from "./src/export.js";

it("keeps the SDK font sequence and resolves each cell to its original font", () => {
  const examples: [CellAppearance, string][] = [
    [{ fontFamily: "Calibri", fontSize: 11 }, "sz name"],
    [{ color: "#123456" }, "sz color name"],
    [{ underline: true }, "u sz name"],
    [{ underline: true, color: "#123456" }, "u sz color name"],
    [{ fontSize: 18 }, "sz name"],
    [{ fontFamily: "Georgia" }, "sz name"],
    [{ bold: true, color: "#123456", fill: "#FFFFFF" }, "b sz color name"],
    [{ bold: true, color: "#123456", fill: "#FFEEAA" }, "b sz color name"],
    [{ bold: true, color: "#F01234", fill: "#FFEEAA" }, "b sz color name"],
    [
      {
        bold: true,
        italic: true,
        underline: true,
        color: "#FF2211",
        fontSize: 18,
        fontFamily: "Times New Roman",
      },
      "b i u sz color name",
    ],
  ];
  const book = createWorkbook(
    [
      {
        id: "s",
        name: "Fonts",
        cells: examples.map((_, row) => ({ row, column: 0, value: row })),
      },
    ],
    1900,
    examples.map(([appearance], row) => ({
      sheetId: "s",
      row,
      column: 0,
      columns: 1,
      rows: 1,
      appearance,
    })),
  );
  const parts = unzipSync(encodeXlsx(book, "formatted"));
  const xml = (name: string) =>
    new DOMParser().parseFromString(
      strFromU8(parts["xl/" + name + ".xml"]),
      "application/xml",
    );
  const styles = xml("styles");
  const fonts = styles.querySelectorAll("fonts > font");
  const xfs = styles.querySelectorAll("cellXfs > xf");
  const sheet = xml("worksheets/sheet1");
  const ids = examples.map(([style, order], row) => {
    const cell = sheet.querySelector('c[r="A' + (row + 1) + '"]')!;
    const index = Number(cell.getAttribute("s") ?? 0);
    const fontId = Number(xfs[index].getAttribute("fontId"));
    const font = fonts[fontId];
    expect([...font.children].map((c) => c.localName).join(" ")).toBe(order);
    expect(font.querySelector("name")?.getAttribute("val")).toBe(
      style.fontFamily ?? "Calibri",
    );
    expect(font.querySelector("sz")?.getAttribute("val")).toBe(
      String(style.fontSize ?? 11),
    );
    expect(font.querySelector("color")?.getAttribute("rgb")).toBe(
      style.color ? "FF" + style.color.slice(1) : undefined,
    );
    return { index, fontId };
  });
  expect(ids[0].fontId).toBe(0);
  expect(ids[6].fontId).toBe(ids[7].fontId);
  expect(ids[6].index).not.toBe(ids[7].index);
  expect(ids[7].fontId).not.toBe(ids[8].fontId);
});
