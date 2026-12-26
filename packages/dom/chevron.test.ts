import { readFileSync } from "node:fs";
import { expect, it } from "vitest";
import { ChevronDown } from "lucide";

it("shares the installed Lucide ChevronDown between native fields and toolbar choices", () => {
  const css = decodeURIComponent(
    readFileSync(new URL("./style.css", import.meta.url), "utf8").replace(
      /%(?![\da-f]{2})/gi,
      "%25",
    ),
  );
  const d = String(ChevronDown[0][1].d);
  expect(css).not.toContain("▾");
  expect(css.split(d)).toHaveLength(2);
  expect(css).toContain("viewBox='0 0 24 24'");
  expect(css).toContain("stroke-linejoin='round'");
});
