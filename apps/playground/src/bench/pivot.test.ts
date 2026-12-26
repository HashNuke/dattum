import { it, expect } from "vitest";
import { pivotRun } from "./pivot";
it.each([4, 128])(
  "checks one changed group against an independent total for %i regions",
  (regions) => {
    const run = pivotRun(1024, regions);
    expect(run).toMatchObject({
      scenario: "pivot.refresh",
      rows: 1024,
      regions,
      initialGroups: regions * 2,
      refreshGroups: regions,
      filtered: 512,
      changed: 1,
      total: 1025,
    });
    expect(run.refreshMs).toBeGreaterThanOrEqual(0);
  },
);
