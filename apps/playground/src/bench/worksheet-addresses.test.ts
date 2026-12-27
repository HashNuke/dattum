import * as core from "@dattum/core";
import { expect, it, vi } from "vitest";
import { addressWorkload } from "./worksheet-addresses";

it("compares the same verified single cells, reversed ranges and cross-sheet jumps in both orders", () => {
  const data = addressWorkload(300);
  expect(data).toMatchObject({
    scenario: "worksheet.addresses",
    rows: 300,
    revision: 0,
    rounds: 6,
    jumps: 200,
    changes: 0,
    reversed: 50,
    switches: 100,
    selected: "A2:B300",
    last: "XFD1048576",
  });
  for (const times of [data.direct, data.box]) {
    expect(times).toHaveLength(6);
    for (const time of times) expect(time).toBeGreaterThanOrEqual(0);
  }
  expect(data.directMs).toBeGreaterThanOrEqual(0);
  expect(data.boxMs).toBeGreaterThanOrEqual(0);
});

it("rejects an incorrect submission even when later jumps recover", () => {
  const create = core.createNameBox;
  const spy = vi.spyOn(core, "createNameBox").mockImplementationOnce((p) => {
    const box = create(p);
    vi.spyOn(box, "submit").mockImplementationOnce(() => p.getSnapshot());
    return box;
  });
  try {
    expect(() => addressWorkload(300)).toThrow(/destination|publication/i);
  } finally {
    spy.mockRestore();
  }
});
