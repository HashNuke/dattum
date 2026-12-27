import { it, expect, vi } from "vitest";
import { createWorkspace } from "./workspace";
import { createWorkbook, copySelection } from "@dattam/core";
import { clipboardJob, selectionLabel } from "./clipboard-job";

it("keeps a labelled in-flight operation and its outcome across switches without retaining any payload", () => {
  const store = createWorkspace();
  const doc = store.getSnapshot().active;
  doc.presenter.extend({ row: 3, column: 5 });
  const label = selectionLabel(doc);
  expect(label).toBe("Sales workbook · Sales · C2:F4");
  const notify = vi.fn();
  const stop = clipboardJob.watch(notify);
  try {
    const finish = clipboardJob.begin(label);
    expect(clipboardJob.read()).toEqual({ label, status: "pending" });
    store.newBlank();
    expect(() => clipboardJob.begin("later")).toThrow(/pending/);
    clipboardJob.dismiss();
    expect(clipboardJob.read()?.status).toBe("pending");
    finish(false);
    expect(clipboardJob.read()).toEqual({ label, status: "failed" });
    const done = clipboardJob.begin("Book 1");
    finish(true);
    expect(clipboardJob.read()?.status).toBe("pending");
    done(true);
    expect(clipboardJob.read()?.status).toBe("copied");
    clipboardJob.dismiss();
    expect(clipboardJob.read()).toBeUndefined();
    expect(notify).toHaveBeenCalledTimes(5);
  } finally {
    stop();
    store.dispose();
  }
});
it("withholds formula source on import and supports source and raw output on an authored worksheet", async () => {
  const store = createWorkspace(async () => ({
    inputLimit: 100,
    exportXlsx: vi.fn(),
    importXlsx: vi.fn().mockResolvedValue({
      dialect: "transitional",
      declaration: "undeclared",
      edition: "unknown",
      observedParts: [],
      workbook: createWorkbook([
        {
          name: "Items",
          id: "s",
          cells: [{ row: 0, column: 0, value: { formula: "1+2", cached: 3 } }],
        },
      ]),
      blocked: [],
      warnings: [],
      decodeMs: 1,
      deliveryMs: 1,
    }),
  }));
  const sample = store.getSnapshot().active.presenter;
  sample.select({ row: 1, column: 4 });
  expect(copySelection(sample, { formulas: true }).text).toBe("'=C2*D2");
  await store.openXlsx(new File(["x"], "book.xlsx"));
  const imported = store.getSnapshot().active.presenter;
  expect(copySelection(imported).text).toBe("3");
  expect(() => copySelection(imported, { formulas: true })).toThrow(
    /permitted/,
  );
  store.dispose();
});

it("isolates observer exceptions from the pending write and other observers", () => {
  const stop = clipboardJob.watch(() => {
    throw Error("broken observer");
  });
  const notify = vi.fn();
  const stopListening = clipboardJob.watch(notify);
  try {
    const finish = clipboardJob.begin("ABC");
    finish(false);
    expect(clipboardJob.read()?.status).toBe("failed");
    expect(notify).toHaveBeenCalledTimes(2);
  } finally {
    stop();
    stopListening();
    clipboardJob.dismiss();
  }
});
