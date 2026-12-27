import { it, expect } from "vitest";
import { formulaModel, calculateWorkload } from "./formulas";
it("replays sales, copy, invalid edits and cycle recovery with a shared presenter", () => {
  const p = formulaModel(),
    state = p.getSnapshot;
  expect(state().result).toBe("9");
  p.units();
  expect(state().result).toBe("18");
  p.save("=1+");
  expect(state().error).toBeTruthy();
  expect(state().revision).toBe(1);
  p.cycle();
  expect(state().result).toBe("#CYCLE!");
  p.undo();
  expect(state().result).toBe("18");
  p.copy();
  expect(state().source).toBe("=$C3*D$2");
  p.dispose();
});
it("checks independent, fan-out and chain recalc separately", () => {
  for (const mode of ["chain", "fanout", "independent"] as const) {
    const r = calculateWorkload(200, mode);
    expect(r.evaluated).toBe(mode === "independent" ? 1 : 200);
    expect(r.result).toBe(mode === "chain" ? 202 : 3);
  }
});
it("requires a draft to be resolved before formula commands", () => {
  const p = formulaModel();
  p.view.select({ row: 1, column: 2 });
  p.view.draft("33");
  p.save("=1");
  p.units();
  p.cycle();
  p.copy();
  expect(p.getSnapshot().revision).toBe(0);
  expect(p.view.getSnapshot().draft).toBe("33");
  p.dispose();
});
it("preserves numeric-looking text through a chain of unary plus formulas", () => {
  const r = calculateWorkload(200, "unary");
  expect(r).toMatchObject({
    scenario: "formula.unary",
    evaluated: 200,
    result: "02",
  });
});

it("previews a formula in a detached sheet, shows its inputs and recovers without committing", () => {
  const model = formulaModel();
  const start = model.getSnapshot();
  model.preview("=C2*D2+3");
  expect(model.getSnapshot()).toMatchObject({
    address: "E2",
    result: "9",
    revision: 0,
    source: "=C2*D2",
    preview: "E2 would show 12. References C2, D2.",
  });
  expect(model.getSnapshot().stats).toEqual(start.stats);
  model.preview("=1+");
  expect(model.getSnapshot().error).toBeTruthy();
  expect(model.getSnapshot().preview).toBe("");
  model.preview("=E2+1");
  expect(model.getSnapshot().preview).toContain("#CYCLE!");
  model.preview("=2+3");
  expect(model.getSnapshot().preview).toBe("E2 would show 5.");
  model.clearPreview();
  expect(model.getSnapshot().preview).toBe("");
  model.units();
  expect(model.getSnapshot().result).toBe("18");
  model.preview("=C2*D2+3");
  expect(model.getSnapshot().preview).toContain("E2 would show 21.");
  model.save("=C2*D2+3");
  expect(model.getSnapshot()).toMatchObject({
    result: "21",
    revision: 2,
    preview: "",
  });
  model.dispose();
});
