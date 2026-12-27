import { readFileSync, readdirSync } from "node:fs";
import { expect, it } from "vitest";

const root = new URL("../../", import.meta.url);
const read = (path: string) => readFileSync(new URL(path, root), "utf8");
const packages = ["core", "dom", "formulas", "react", "xlsx"];
const scope = (name: string) => "@dattum/" + name;
const project = JSON.parse(read("package.json"));
const lock = JSON.parse(read("package-lock.json"));
const author = "Akash Manohar John";

// Verify the local graph without asking the public registry to resolve it.
// Use the core version so these checks remain valid for later releases.
const version = JSON.parse(read("packages/core/package.json")).version;
it("reserves publishing for the synchronized Dattum workspaces", () => {
  expect(project).toMatchObject({ name: "dattum", private: true });
  expect(version).not.toBe("0.0.0");
  expect(JSON.parse(read("apps/playground/package.json"))).toMatchObject({
    name: scope("playground"),
    private: true,
    dependencies: Object.fromEntries(
      packages.map((name) => [scope(name), version]),
    ),
  });
  const published = readdirSync(new URL("packages/", root), {
    withFileTypes: true,
  })
    .filter((entry) => entry.isDirectory())
    .map((entry) => entry.name)
    .sort();
  expect(published).toEqual(packages);
  expect(JSON.parse(read(".changeset/config.json"))).toMatchObject({
    access: "public",
    changelog: false,
    fixed: [packages.map(scope)],
  });
  expect(lock.name).toBe(project.name);
});

it.each(packages)(
  "ships %s with author attribution and exact sibling dependencies",
  (name) => {
    const dir = "packages/" + name;
    const manifest = JSON.parse(read(dir + "/package.json"));
    expect(read("CHANGELOG.md")).toContain(
      "[" + scope(name) + "](" + dir + "/CHANGELOG.md)",
    );
    expect(manifest).toMatchObject({
      name: scope(name),
      version,
      author,
      license: "Apache-2.0",
      publishConfig: { access: "public" },
      repository: {
        type: "git",
        url: "git+https://github.com/HashNuke/dattum.git",
        directory: dir,
      },
    });
    expect(manifest.private).not.toBe(true);
    expect(manifest.files).toEqual(
      expect.arrayContaining(["dist", "LICENSE", "NOTICE"]),
    );
    expect(read(dir + "/LICENSE")).toBe(read("LICENSE"));
    expect(read(dir + "/NOTICE")).toBe(read("NOTICE"));
    expect(read("NOTICE")).toContain("Dattum\nCopyright 2026 " + author);
    const deps = Object.entries(manifest.dependencies ?? {}).filter(([dep]) =>
      dep.startsWith("@dattum/"),
    );
    const expected =
      name === "formulas"
        ? []
        : name === "core"
          ? ["formulas"]
          : name === "react"
            ? ["core", "dom"]
            : ["core"];
    expect(Object.fromEntries(deps)).toEqual(
      Object.fromEntries(expected.map((n) => [scope(n), version])),
    );
    expect(lock.packages[dir]).toMatchObject({
      version,
      license: manifest.license,
    });
    expect(lock.packages["node_modules/" + scope(name)]).toMatchObject({
      link: true,
      resolved: dir,
    });
  },
);

// Future releases can add Unreleased entries independently. All five
// histories share the dated versions and publish on the same day.
const releases = (dir: string) =>
  read(dir + "/CHANGELOG.md").match(
    /^## [0-9]+\.[0-9]+\.[0-9]+ - \d{4}-\d{2}-\d{2}$/gm,
  ) ?? [];
it.each(packages)(
  "includes a standalone guide and release history for %s",
  (name) => {
    const dir = "packages/" + name;
    const guide = read(dir + "/README.md");
    expect(guide).toContain("# " + scope(name));
    expect(guide).toMatch(/npm install [^\n]*@dattum\//);
    expect(guide).toContain('from "' + scope(name) + '"');
    expect(guide).toContain("Apache-2.0");
    expect(guide).toContain(author);
    const dates = releases(dir);
    expect(dates).toEqual(releases("packages/core"));
    expect(dates[0]?.split(" ")[1]).toBe(version);
    expect(JSON.parse(read(dir + "/package.json")).files).toContain(
      "CHANGELOG.md",
    );
  },
);
