import { makeInventory } from "./inventory.js";
import { inputFailure } from "./input-issue.js";

self.onmessage = async ({ data }: { data: { bytes: ArrayBuffer } }) => {
  try {
    const start = performance.now();
    const report = await makeInventory(new Uint8Array(data.bytes));
    const { incoming, outgoing, owners, targets, categories } = report;
    const transfer = [
      owners.buffer,
      targets.buffer,
      categories.buffer,
      incoming.indices.buffer,
      incoming.starts.buffer,
      outgoing.indices.buffer,
      outgoing.starts.buffer,
    ] as ArrayBuffer[];
    // A reproducible estimate for comparison across hosts. Structured clone
    // has its own engine-dependent overhead beyond raw buffers and labels.
    let chars = report.sourceSha256.length;
    for (const p of report.parts)
      chars +=
        p.name.length +
        p.sha256.length +
        p.role.length +
        (p.mediaType?.length ?? 0);
    for (const id of report.ids) chars += id.length;
    const reportBytes =
      2 * chars + transfer.reduce((sum, b) => sum + b.byteLength, 0);
    self.postMessage(
      {
        result: { report, reportBytes, inspectMs: performance.now() - start },
        sentAt: performance.timeOrigin + performance.now(),
      },
      { transfer },
    );
  } catch (error) {
    self.postMessage(inputFailure(error));
  }
};
