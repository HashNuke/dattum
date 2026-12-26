import { it, expect } from "vitest";
import { dependencyModel, dependencyWorkload } from "./dependency-model";
it("shows direct occurrences, downstream impact, highlights and dynamic coverage", () => {
  const p = dependencyModel(),
    state = p.getSnapshot;
  expect(state().lines).toHaveLength(4);
  expect(state().owners).toEqual(["D2", "D3", "D4"]);
  p.query("B:B", true);
  expect(state().lines).toHaveLength(5);
  p.target("B5");
  expect(state().lines).toHaveLength(6);
  p.target("missing");
  expect(state().incomplete).toBe(true);
  p.query("bad", false);
  expect(state().error).toBeTruthy();
  p.query("B2:B10", false);
  expect(state().lines).toHaveLength(4);
  p.dispose();
});
it("checks first-page, full column, rectangle and runtime edge churn", () => {
  expect(dependencyWorkload(200)).toMatchObject({
    scenario: "dependency.lookup",
    point: 1,
    whole: 200,
    rectangle: 9,
    observed: 1,
  });
});
