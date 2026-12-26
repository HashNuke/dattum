import { it, expect } from "vitest";
import { transformModel, insertionWorkload } from "./transform-model";
it("rehearses structural previews, cancellation, conflict retry, protection and undo", () => {
  const model = transformModel(),
    state = model.getSnapshot;
  model.preview("row");
  expect(state().lines.join(" ")).toContain("B2:B11");
  model.cancel();
  expect(state().revision).toBe(0);
  model.preview("retarget");
  expect(state().lines).toHaveLength(1);
  model.compete();
  model.commit();
  expect(state().message).toContain("Stale");
  model.preview("retarget");
  model.commit();
  expect(state().formula).toBe("=$C$5+C5");
  model.undo();
  expect(state().formula).toBe("=$B$5+B5");
  model.redo();
  expect(state().formula).toBe("=$C$5+C5");
  model.dispose();
  const protectedModel = transformModel();
  protectedModel.protect(true);
  protectedModel.preview("row");
  expect(protectedModel.getSnapshot().message).toContain("Protected");
  protectedModel.dispose();
});
it("checks early, middle and late insertions independently", () => {
  const report = insertionWorkload(200);
  expect(report.measurements.map((x) => x.moved)).toEqual([200, 100, 1]);
});
it("keeps the competing edit available after column insertion", () => {
  const model = transformModel();
  model.preview("column");
  model.commit();
  model.preview("row");
  model.compete();
  expect(model.getSnapshot()).toMatchObject({
    pending: true,
    message: "A1 changed",
  });
  model.commit();
  expect(model.getSnapshot().message).toContain("Stale");
  model.dispose();
});
