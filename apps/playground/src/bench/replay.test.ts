import { it, expect } from "vitest";
import { replay } from "./replay";
it("matches independent selection and data in core and presenter paths", async () => {
  const core = await replay("core");
  const view = await replay("presenter");
  expect(core.digest).toBe(view.digest);
  expect(core).toMatchObject({
    publications: 3,
    emissions: null,
    mountedCells: null,
    focus: null,
    leakedCallbacks: 0,
  });
  expect(view).toMatchObject({
    publications: 3,
    emissions: 8,
    leakedCallbacks: 0,
  });
  expect(view.stages.commit.modelMs).toBeGreaterThanOrEqual(0);
  expect(view.stages.cancel.modelMs).toBeNull();
  expect(view.stages.cancel.presenterMs).toBeGreaterThanOrEqual(0);
  expect(view.stages.commit.domMs).toBeNull();
  expect(core.stages.cancel.dispatchMs).toBeNull();
});
