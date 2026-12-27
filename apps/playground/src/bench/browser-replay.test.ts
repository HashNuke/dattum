// @vitest-environment jsdom
import { it, expect } from "vitest";
import { replay } from "./replay";
import { mountPath } from "./mount-path";
it.each(["dom", "react"] as const)(
  "checks focus, projection and cleanup on repeated %s mounts",
  async (path) => {
    const host = document.createElement("div");
    document.body.append(host);
    try {
      for (let i = 0; i < 2; i++) {
        const result = await replay(
          path,
          mountPath(host, async () => {}),
        );
        expect(result).toMatchObject({
          emissions: 8,
          publications: 3,
          mountedCells: 1600,
          leakedCallbacks: 0,
          focus: "selected",
        });
        expect(result.stages.commit.domMs).toBeGreaterThanOrEqual(0);
        expect(host.childElementCount).toBe(0);
      }
    } finally {
      host.remove();
    }
  },
);
it("detects an ignored interaction and a skipped presenter cleanup", async () => {
  const host = document.createElement("div");
  document.body.append(host);
  const mount = mountPath(host, async () => {});
  try {
    await expect(
      replay("dom", (...args) => ({ ...mount(...args), act: () => {} })),
    ).rejects.toThrow();
    await expect(
      replay("dom", (...args) => {
        const driver = mount(...args);
        args[1].subscribe(() => {});
        return driver;
      }),
    ).rejects.toThrow(/leak/i);
  } finally {
    host.remove();
  }
});
import { SET_FIELD_COMMAND } from "@dattum/core";
it.each(["other cell", "probe"] as const)(
  "fails a false positive for %s",
  async (problem) => {
    const host = document.createElement("div");
    document.body.append(host);
    try {
      await expect(
        replay("dom", (path, view) => {
          const driver = mountPath(host, async () => {})(path, view);
          return {
            ...driver,
            verify(...args) {
              if (problem === "other cell")
                host.querySelector("td")!.textContent = "bad";
              return driver.verify(...args);
            },
            dispose() {
              driver.dispose();
              if (problem === "probe")
                view.editor.registerCommand(SET_FIELD_COMMAND, () => true);
            },
          };
        }),
      ).rejects.toThrow(problem === "probe" ? /probe/ : /rendered/);
    } finally {
      host.remove();
    }
  },
);
