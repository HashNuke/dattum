import { it, expect } from "vitest";
import {
  validateRecords,
  parseField,
  formatField,
  type StrictColumn,
} from "./src/index.js";
const columns = [
  { field: "sku", type: "text", title: "SKU" },
  {
    field: "stock",
    type: "number",
    title: "Stock",
    integer: true,
    min: 0,
    max: 50,
  },
  { field: "arrival", type: "date", title: "Arrival", nullable: true },
  { field: "active", type: "boolean", title: "Active" },
  {
    field: "status",
    type: "singleSelect",
    title: "Status",
    options: [
      { id: "s", label: "Sent" },
      { id: "b", label: "Backlog" },
    ],
  },
] as const;
const record = {
  id: "p",
  sku: "0012",
  stock: 0,
  arrival: null,
  active: false,
  status: "s",
};
it("owns canonical records and deeply frozen schema, distinguishing empty text, zero, false and null", () => {
  const copy = structuredClone(record);
  const result = validateRecords(columns, [
    copy,
    { ...record, id: "q", sku: "", arrival: "2000-02-29" },
  ]);
  if (!result.ok) throw Error();
  copy.sku = "changed";
  expect(result.rows[0]).toEqual(record);
  expect(result.rows[1].sku).toBe("");
  expect(Object.isFrozen(result.rows[1])).toBe(true);
  expect(Object.isFrozen(result.columns[4].options[0])).toBe(true);
  expect(formatField(columns[4], "b")).toBe("Backlog");
});
it("rejects malformed schemas, missing fields, unknown fields and duplicate identities before opening", () => {
  for (const bad of [
    [],
    [...columns, columns[0]],
    [{ ...columns[0], field: "id" }],
    [{ ...columns[1], min: 100 }],
    [{ ...columns[1], integer: "yes" }],
    [
      {
        ...columns[4],
        options: [columns[4].options[0], columns[4].options[0]],
      },
    ],
    [{ ...columns[0], type: "invalid" }],
    [{ ...columns[0], nullable: 0 }],
  ]) {
    expect(validateRecords(bad, [record])).toMatchObject({
      ok: false,
      error: { code: "schema" },
    });
  }
  const { sku, ...missing } = record;
  expect(sku).toBe("0012");
  for (const [code, row] of [
    ["missing", missing],
    ["unknownField", { ...record, extra: "x" }],
    ["duplicateId", record],
    ["invalidId", { ...record, id: "" }],
  ] as const) {
    expect(
      validateRecords(columns, [
        record,
        {
          ...row,
          ...(code === "duplicateId" || code === "invalidId"
            ? {}
            : { id: "q" }),
        },
      ]),
    ).toMatchObject({ ok: false, error: { code, sourceRow: 1 } });
  }
});
it("reports typed failures at their original location without echoing raw values", () => {
  for (const [field, value] of [
    ["sku", 123],
    ["active", null],
    ["stock", "secret"],
    ["stock", 1.3],
    ["stock", 51],
    ["stock", -1],
    ["stock", NaN],
    ["arrival", "1900-02-29"],
    ["arrival", "0000-01-01"],
    ["arrival", "2026-04-31"],
    ["status", "Sent"],
  ] as const) {
    const result = validateRecords(columns, [{ ...record, [field]: value }]);
    expect(result).toMatchObject({
      ok: false,
      error: { sourceRow: 0, id: "p", field, expected: expect.any(String) },
    });
    expect(JSON.stringify(result)).not.toContain("secret");
  }
});
it("separates text entry from canonical typed values", () => {
  const number: StrictColumn = { field: "n", title: "N", type: "number" };
  for (const [s, n] of [
    ["+1", 1],
    [".5", 0.5],
    ["1.", 1],
    ["-0", 0],
    ["2e2", 200],
  ] as const)
    expect(parseField(number, s)).toBe(n);
  for (const s of ["1e400", " 1", "1 ", "", "3 units", "1,5", "0xff"])
    expect(() => parseField(number, s)).toThrow();
  expect(parseField(columns[3], "TrUe")).toBe(true);
  expect(() => parseField(columns[3], "1")).toThrow();
  expect(parseField(columns[4], "Sent")).toBe("s");
  expect(() =>
    parseField(
      {
        ...columns[4],
        options: [
          { id: "a", label: "b" },
          { id: "b", label: "B" },
        ],
      },
      "b",
    ),
  ).toThrow(/ambiguous/i);
  expect(parseField(columns[0], "")).toBe("");
  expect(() => parseField(columns[2], "2025-2-2")).toThrow();
});
it("rejects empty integer intervals and nonzero decimal underflow", () => {
  expect(validateRecords([{ ...columns[1], min: 0.1, max: 0.9 }], []).ok).toBe(
    false,
  );
  expect(() => parseField(columns[1], "-1e-500")).toThrow();
  expect(parseField(columns[1], "0e-500")).toBe(0);
});
