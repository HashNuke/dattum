import { it, expect } from "vitest";
import { formatNumber } from "./src/index.js";
it("formats explicit decimal, currency and percentage codes in the requested locale", () => {
  expect(formatNumber(0.125, "0.0%")).toBe("12.5%");
  expect(formatNumber(0.125, "0.00")).toBe("0.13");
  expect(formatNumber(1234.5, "#,##0.00", { locale: "de-DE" })).toBe(
    "1.234,50",
  );
  expect(formatNumber(-1234.5, '"$"#,##0.00')).toBe("-$1,234.50");
  expect(formatNumber(1.25, "General")).toBe("1.25");
  expect(() => formatNumber(1, "unsupported")).toThrow(/format/);
  expect(() => formatNumber(Infinity, "General")).toThrow();
});
it("handles the fictitious leap day without leaking local time zones", () => {
  const date = (n: number) => formatNumber(n, "yyyy-mm-dd");
  expect([0, 1, 59, 60, 61.99, 2958465].map(date)).toEqual([
    "1900-01-00",
    "1900-01-01",
    "1900-02-28",
    "1900-02-29",
    "1900-03-01",
    "9999-12-31",
  ]);
  expect(formatNumber(0, "yyyy-mm-dd", { dateSystem: 1904 })).toBe(
    "1904-01-01",
  );
  expect([date(-1), date(2958466), date(Number.MAX_VALUE)]).toEqual([
    "#####",
    "#####",
    "#####",
  ]);
  expect(formatNumber(0.5, "hh:mm:ss")).toBe("12:00:00");
  expect(formatNumber(1.9999999, "hh:mm:ss")).toBe("00:00:00");
});
it("handles common second ties and rejects invalid locale cache inputs", () => {
  expect(formatNumber(1 + 86399.5 / 86400, "hh:mm:ss")).toBe("00:00:00");
  expect(() =>
    formatNumber(1, "0.00", { locale: 42 as unknown as string }),
  ).toThrow(RangeError);
});
