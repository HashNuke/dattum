import { describe, expect, it } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { DownloadEffects } from "./DownloadEffects";

describe("download disclosure", () => {
  it.each(["strict", "transitional"] as const)(
    "identifies the %s formatted output and both hidden counts",
    (dialect) => {
      const html = renderToStaticMarkup(
        <DownloadEffects
          message="Anyone with this file can read all of its sheets."
          summary={{
            mode: "formatted",
            dialect,
            openingSheet: "<Inventory>",
            hidden: 1,
            veryHidden: 2,
          }}
        />,
      );
      expect(html).toMatch(/Anyone with this file/);
      expect(html).toMatch(/1 hidden sheet\b/);
      expect(html).toMatch(/2 very hidden sheets\b/);
      expect(html).toContain("&lt;Inventory&gt;");
      expect(html).toContain("Formatted XLSX");
      expect(html).toContain(dialect === "strict" ? "Strict" : "Transitional");
      expect(html).toMatch(/without saved results/);
      expect(html).toMatch(/reopen.*save.*edit/i);
      expect(html).not.toMatch(/checkbox|omit.*formatting/i);
    },
  );
  it("explains the omissions for a data-only embed", () => {
    const text = renderToStaticMarkup(
      <DownloadEffects
        message="Review"
        summary={{
          mode: "data-only",
          dialect: "strict",
          openingSheet: "Orders",
          hidden: 0,
          veryHidden: 1,
        }}
      />,
    );
    expect(text).toContain("Data-only XLSX");
    expect(text).toMatch(/0 hidden sheets/);
    expect(text).toMatch(/1 very hidden sheet\b/);
    expect(text).toMatch(/formatting, merges and column widths/i);
  });
});
