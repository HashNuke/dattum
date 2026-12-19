import { expect, test } from "vitest";
test("the playground can import both Talika workspaces", async () => {
  expect(await import("@talika/core")).toBeDefined();
  expect(await import("@talika/react")).toBeDefined();
});
