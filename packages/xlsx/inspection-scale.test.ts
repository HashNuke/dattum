import { readFileSync } from "node:fs";
import { serialize } from "node:v8";
import { expect, it, vi } from "vitest";
import { makeInventory } from "./src/inventory.js";
import { readReport } from "./src/report.js";
import { manyRelationships } from "./inspection-sample.js";

const source = new Uint8Array(
  readFileSync(new URL("./fixtures/dialect-strict.xlsx", import.meta.url)),
);
it("indexes 4096 items and 65536 relationships without truncating the last positions or allocating a full page per item", async () => {
  const data = await makeInventory(manyRelationships(source));
  expect(serialize(data).length).toBeLessThan(8 * 1024 * 1024);
  const report = readReport(data);
  expect(report.status).toBe("indexed");
  expect(report.parts.length).toBe(4096);
  expect(report.linkCount).toBe(65536);
  expect(report.connectionCount("package", "outgoing")).toBe(65533);
  const part = report.parts.at(-1)!;
  expect(part.reachable).toBe(true);
  const last = report.connections("package", "outgoing", 65532);
  expect(last).toHaveLength(1);
  expect(last[0].id).toBe("extra65531");
  expect(
    report.connections(last[0].target as number, "incoming").at(-1),
  ).toEqual(last[0]);
}, 20000);
it("reports a partial directory at one relationship beyond the limit", async () => {
  // Cross a DOS timestamp boundary for every header, including the
  // directory. The inventory must still reach the link count check.
  let now = Date.UTC(2026, 0, 1);
  const clock = vi.spyOn(Date, "now").mockImplementation(() => (now += 2000));
  let bytes: ReturnType<typeof manyRelationships>;
  try {
    bytes = manyRelationships(source, 1);
  } finally {
    clock.mockRestore();
  }
  const report = readReport(await makeInventory(bytes));
  expect(report.status).toBe("partial");
  expect(report.issue?.code).toBe("limit");
  expect(report.linkCount).toBe(0);
}, 20000);
