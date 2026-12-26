import { expect, it } from "vitest";
import { renderToStaticMarkup } from "react-dom/server";
import { exercises, ExerciseStep } from "./WorkbookExercise";

it("describes the actual Sales starting point and the recovery before downloading", () => {
  const text = exercises.sales
    .map((step) => renderToStaticMarkup(<ExerciseStep step={step} />))
    .join(" ");
  expect(text).toContain("$90.00");
  expect(text).toContain("$99.00");
  expect(text).toContain("A1:G9");
  expect(text).toContain("Undo");
  expect(text.indexOf("Undo")).toBeLessThan(text.lastIndexOf("200%"));
});

it("shows an empty sheet example users can complete without the starter workbook", () => {
  const text = exercises.blank
    .map((step) => renderToStaticMarkup(<ExerciseStep step={step} />))
    .join(" ");
  expect(text).toContain("Product");
  expect(text).toContain("A2");
  expect(text).toContain("Tab");
  expect(text).toContain("Enter");
  expect(text).toContain("=SUM(C2:C4)");
  expect(text).toContain("$38.00");
  expect(text).toContain("A5:B5");
  expect(text).toContain("A1:C4");
});
