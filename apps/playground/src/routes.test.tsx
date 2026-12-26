import { expect, it } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { Contents, TaskSteps } from "./Contents";
import { examplesByRoute, routes } from "./routes";

it("keeps every direct URL and groups the six spreadsheet tasks independently of order", () => {
  const links = routes.map((id) => examplesByRoute[id]);
  expect(links.map((r) => r.path).sort()).toEqual(
    [
      "/spreadsheet/",
      ...[
        "workbooks",
        "ranges",
        "formulas",
        "formatting",
        "pivots",
        "filters",
        "data-grid",
        "strict",
        "collaboration",
        "presence",
        "embedding",
        "presenter",
        "agents",
        "benchmarks",
      ].map((name) => "/demos/" + name + "/"),
    ].sort(),
  );
  const html = renderToStaticMarkup(<Contents />);
  expect(html.match(/lucide-arrow-right/g)).toHaveLength(links.length);
  expect(html.indexOf('href="/spreadsheet/"')).toBeLessThan(
    html.indexOf('href="/demos/'),
  );
  const [tasks, developer] = html.split("Developer demos");
  for (const link of links) {
    expect(["task", "developer"]).toContain(link.audience);
    const target = 'href="' + link.path + '"';
    expect(link.audience === "task" ? tasks : developer).toContain(target);
    expect(html.split(target)).toHaveLength(2);
  }
  expect(tasks).toContain("/demos/filters/");
  expect(developer).toContain("/demos/benchmarks/");
});

it("gives each everyday example a short walkthrough with a concrete result", () => {
  for (const route of routes) {
    const example = examplesByRoute[route];
    if (example.audience !== "task") continue;
    expect(example.steps.length).toBeGreaterThanOrEqual(2);
    expect(example.steps.length).toBeLessThanOrEqual(4);
    expect(renderToStaticMarkup(<TaskSteps example={example} />)).toContain(
      example.expected,
    );
  }
  expect(examplesByRoute.workspace.expected).toContain("$99.00");
});

it("identifies the developer section as a keyboard destination and explains isolated data", () => {
  const html = renderToStaticMarkup(<Contents />);
  expect(html).toMatch(
    /<h2 id="developer-demos" tabindex="-1">Developer demos/i,
  );
  expect(html).toContain("separate sample data");
});
