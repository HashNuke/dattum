import { it, expect } from "vitest";
import { sharedRoom } from "./shared-room";
it("requires a fresh agent review, recalculates both reports and exports a common snapshot", () => {
  const m = sharedRoom();
  try {
    m.previewAgent(4);
    m.begin(0, 1);
    m.change(0, "6");
    m.commit(0);
    m.acceptAgent();
    expect(m.getSnapshot().notice).toMatch(/stale/i);
    expect(() => m.exportReport()).toThrow();
    m.previewAgent(4);
    m.acceptAgent();
    m.refreshReports();
    const approved = m.exportReport();
    expect(approved.workbook.revision).toBe(3);
    for (const client of m.getSnapshot().clients) {
      expect(client.report.pivot.total.value).toBe(49.5);
      expect(client.report.first).toBe(18);
    }
    m.toggle();
    m.begin(1, 1);
    m.change(1, "3");
    m.commit(1);
    expect(() => m.exportReport()).toThrow();
  } finally {
    m.dispose();
  }
});
it("rechecks permission at agent acceptance without exposing the source workbook", () => {
  const m = sharedRoom();
  try {
    m.previewAgent(4);
    m.toggleAgent();
    m.acceptAgent();
    expect(m.getSnapshot().notice).toMatch(/permission/i);
    expect(m.getSnapshot().clients[0].book.revision).toBe(1);
    expect(m.mismatch()).toMatch(/engine/i);
  } finally {
    m.dispose();
  }
});
