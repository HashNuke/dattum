import { readFileSync } from "node:fs";
import { strFromU8, strToU8, unzipSync, zipSync } from "fflate";
import { expect, it, vi } from "vitest";
import type {
  XlsxPreservationResult,
  preparePreservedXlsx,
} from "@dattum/xlsx/preserve";
import { decodeXlsx } from "../../../packages/xlsx/src/import.js";
import { preservedXlsx } from "../../../packages/xlsx/src/preserve-output.js";
import { readLocalXlsx } from "./local-xlsx.js";
import { createCopyReview } from "./preserved-copy.js";

const original = new Uint8Array(
  readFileSync(
    new URL(
      "../../../packages/xlsx/fixtures/metadata-strict.xlsx",
      import.meta.url,
    ),
  ),
);
const prepare: typeof preparePreservedXlsx = async (bytes, book) => ({
  ...(await preservedXlsx(new Uint8Array(bytes), book)),
  deliveryMs: 0,
});
function pending() {
  let resolve!: (x: XlsxPreservationResult) => void,
    reject!: (e: unknown) => void;
  const promise = new Promise<XlsxPreservationResult>((yes, no) => {
    resolve = yes;
    reject = no;
  });
  return { promise, resolve, reject };
}
async function fixture(worker = prepare, bytes = original.slice()) {
  const file = new File([bytes], "Orders.xlsx");
  const session = await readLocalXlsx(
    file,
    {
      inputLimit: 100000,
      exportXlsx: vi.fn(),
      importXlsx: async (input) => ({
        ...(await decodeXlsx(new Uint8Array(input))),
        deliveryMs: 1,
        decodeMs: 2,
      }),
      preparePreservedXlsx: worker,
    },
    new AbortController().signal,
    () => {},
  );
  const p = session.presenter;
  p.select({ row: 0, column: 1 });
  p.draft("8");
  expect(p.commit()).toBe(true);
  const review = createCopyReview(session);
  const change = vi.fn(),
    stop = review.subscribe(change);
  const save = vi.fn();
  return { review, p, save, change, stop, session };
}
it("keeps candidate bytes private, permits navigation and consumes approval at most once", async () => {
  const { review, save, p, session, stop } = await fixture();
  expect(review.getSnapshot().status).toBe("idle");
  await review.prepare();
  const ready = review.getSnapshot();
  expect(ready).toMatchObject({
    status: "ready",
    copy: {
      changedCells: 1,
      sourceLocation: true,
      documentIds: true,
      removedCaches: 1,
    },
  });
  expect(ready).not.toHaveProperty("copy.bytes");
  p.select({ row: 0, column: 4 });
  expect(review.getSnapshot()).toBe(ready);
  expect(save).not.toHaveBeenCalled();
  review.download(ready, save);
  review.download(ready, save);
  expect(save).toHaveBeenCalledOnce();
  const [bytes, name] = save.mock.calls[0];
  expect(name).toBe("workbook-edited-strict.xlsx");
  expect(
    strFromU8(unzipSync(new Uint8Array(bytes))["xl/worksheets/sheet1.xml"]),
  ).toContain("<v>8</v>");
  expect(new Uint8Array(session.original)).toEqual(original);
  expect(review.getSnapshot().status).toBe("downloaded");
  stop();
  p.dispose();
});
it("invalidates even a cancelled draft during preparation and ignores a late reply", async () => {
  const job = pending(),
    worker = vi
      .fn<typeof preparePreservedXlsx>()
      .mockReturnValueOnce(job.promise)
      .mockImplementation(prepare);
  const { review, p, session, stop, save } = await fixture(worker);
  const started = review.prepare();
  expect(review.getSnapshot().status).toBe("checking");
  const snapshot = session.source.getWorkbook();
  expect(worker).toHaveBeenCalledWith(
    session.original,
    snapshot,
    expect.objectContaining({ signal: expect.any(AbortSignal) }),
  );
  p.draft("10");
  expect(worker.mock.calls[0][2]?.signal?.aborted).toBe(true);
  await review.prepare();
  expect(worker).toHaveBeenCalledOnce();
  expect(review.getSnapshot().status).toBe("draft");
  p.cancel();
  expect(session.source.getWorkbook()).toBe(snapshot);
  expect(review.getSnapshot().status).toBe("stale");
  await review.prepare();
  const latest = review.getSnapshot();
  job.resolve({ status: "refused", reason: "package", deliveryMs: 1 });
  await started;
  expect(review.getSnapshot()).toBe(latest);
  review.download(latest, save);
  expect(save).toHaveBeenCalledOnce();
  stop();
  p.dispose();
});
it.each(["draft", "edit", "undo", "close", "cancel", "dispose"])(
  "rejects a reviewed download after %s",
  async (action) => {
    const { review, p, save, stop } = await fixture();
    await review.prepare();
    const ready = review.getSnapshot();
    if (action === "draft") {
      p.draft("10");
      p.cancel();
    }
    if (action === "edit") {
      p.draft("10");
      p.commit();
    }
    if (action === "undo") p.undo();
    if (action === "close") stop();
    if (action === "cancel") review.cancel();
    if (action === "dispose") p.dispose();
    review.download(ready, save);
    expect(save).not.toHaveBeenCalled();
    if (action === "undo") {
      await review.prepare();
      expect(review.getSnapshot().status).toBe("unchanged");
      p.redo();
      await review.prepare();
      expect(review.getSnapshot().status).toBe("ready");
      review.download(ready, save);
      expect(save).not.toHaveBeenCalled();
    }
    stop();
    p.dispose();
  },
);
it("retains the right source after an identical projection replaces the session", async () => {
  const path = "xl/workbook.xml",
    files = unzipSync(original);
  const xml = strFromU8(files[path]);
  expect(xml).toContain("synthetic");
  files[path] = strToU8(xml.replace("synthetic", "other-office"));
  const first = await fixture(),
    second = await fixture(
      prepare,
      zipSync(files, { mtime: new Date(2000, 0, 1) }),
    );
  expect(first.p.getSnapshot().book).toEqual(second.p.getSnapshot().book);
  await first.review.prepare();
  const old = first.review.getSnapshot();
  first.stop();
  await second.review.prepare();
  first.review.download(old, second.save);
  second.review.download(old, second.save);
  expect(second.save).not.toHaveBeenCalled();
  second.review.download(second.review.getSnapshot(), second.save);
  const result = new Uint8Array(second.save.mock.calls[0][0]);
  expect(strFromU8(unzipSync(result)[path])).toContain("other-office");
  second.stop();
  first.p.dispose();
  second.p.dispose();
});
it("aborts pending work on close and tolerates a strict-mode reconnect", async () => {
  const job = pending(),
    worker = vi
      .fn<typeof preparePreservedXlsx>()
      .mockReturnValueOnce(job.promise)
      .mockImplementation(prepare);
  const { review, change, stop, p } = await fixture(worker);
  const active = review.prepare();
  stop();
  expect(worker.mock.calls[0][2]?.signal?.aborted).toBe(true);
  const count = change.mock.calls.length;
  const close = review.subscribe(change);
  expect(review.getSnapshot().status).toBe("idle");
  job.reject(Error("late"));
  await active;
  expect(change).toHaveBeenCalledTimes(count);
  await review.prepare();
  expect(review.getSnapshot().status).toBe("ready");
  close();
  p.dispose();
});
it("supports refusal and failure recovery while keeping worker diagnostics private", async () => {
  const worker = vi
    .fn<typeof preparePreservedXlsx>()
    .mockResolvedValueOnce({
      status: "refused",
      reason: "worksheet",
      deliveryMs: 1,
    })
    .mockRejectedValueOnce(Error("private file name"))
    .mockImplementation(prepare);
  const { review, p, save, stop } = await fixture(worker);
  await review.prepare();
  expect(review.getSnapshot()).toMatchObject({
    status: "refused",
    reason: "worksheet",
  });
  await review.prepare();
  expect(review.getSnapshot().status).toBe("failed");
  expect(JSON.stringify(review.getSnapshot())).not.toContain("private");
  await review.prepare();
  expect(review.getSnapshot().status).toBe("ready");
  const ready = review.getSnapshot();
  review.download(ready, () => {
    throw Error("private destination");
  });
  expect(review.getSnapshot().status).toBe("failed");
  review.download(ready, save);
  expect(save).not.toHaveBeenCalled();
  stop();
  p.dispose();
});
it.each(["pending", "ready"])(
  "expires a %s check when another observer immediately cancels a draft",
  async (when) => {
    const { p, review, save, stop } = await fixture();
    stop();
    const cancel = p.subscribe(() => {
      if (p.getSnapshot().mode === "edit") p.cancel();
    });
    const close = review.subscribe(() => {});
    const job = review.prepare();
    if (when === "ready") await job;
    const previous = review.getSnapshot();
    p.draft("9");
    expect(p.getSnapshot().mode).toBe("navigate");
    await job;
    review.download(previous, save);
    review.download(review.getSnapshot(), save);
    expect(save).not.toHaveBeenCalled();
    expect(review.getSnapshot().status).toBe("stale");
    cancel();
    close();
    p.dispose();
  },
);
it("contains a broken subscriber without stranding a check or skipping later observers", async () => {
  const { p, review, stop } = await fixture();
  const broken = review.subscribe(() => {
    throw Error("private listener details");
  });
  const next = vi.fn();
  const close = review.subscribe(next);
  await review.prepare();
  expect(next).toHaveBeenCalledTimes(2);
  expect(review.getSnapshot().status).toBe("ready");
  review.cancel();
  await review.prepare();
  expect(review.getSnapshot().status).toBe("ready");
  broken();
  close();
  stop();
  p.dispose();
});
