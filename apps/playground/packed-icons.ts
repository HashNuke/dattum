import assert from "node:assert/strict";
import type { Page } from "playwright";
import {
  Bold,
  Clipboard,
  Copy,
  Grid2x2,
  Italic,
  PaintBucket,
  Redo,
  RemoveFormatting,
  Table2,
  TextAlignCenter,
  TextAlignEnd,
  TextAlignStart,
  Underline,
  Undo,
  WrapText,
  Baseline,
  Sigma,
  SquareFunction,
  type IconNode,
} from "lucide";

/** Check the shipped Home strokes against the installed Lucide originals.
 * Sampling both ways catches both missing strokes and extra segments.
 * The bucket and formula icons round details below a pixel on the 24-unit icon grid.
 */
export function checkHomeIcons(page: Page) {
  return checkStrokes(page, {
    paste: Clipboard,
    copy: Copy,
    copyCsv: Table2,
    bold: Bold,
    italic: Italic,
    underline: Underline,
    border: Grid2x2,
    fill: PaintBucket,
    fontColor: Baseline,
    left: TextAlignStart,
    center: TextAlignCenter,
    right: TextAlignEnd,
    wrap: WrapText,
    undo: Undo,
    redo: Redo,
    clearStyle: RemoveFormatting,
  });
}
export function checkFormulaIcons(page: Page) {
  return checkStrokes(page, { autoSum: Sigma, showFormulas: SquareFunction });
}
async function checkStrokes(page: Page, originals: Record<string, IconNode>) {
  const distances = await page.evaluate((icons) => {
    return Object.entries(icons).map(([id, icon]) => {
      const svg = document.querySelector('[data-command="' + id + '"] svg')!;

      const referenceSvg = svg.cloneNode(false) as SVGSVGElement;
      referenceSvg.style.cssText =
        "position:fixed;opacity:0;pointer-events:none";
      document.body.append(referenceSvg);
      const reference = icon.map(([tag, attributes]) => {
        const node = document.createElementNS(
          "http://www.w3.org/2000/svg",
          tag,
        );
        for (const [name, value] of Object.entries(attributes))
          node.setAttribute(name, String(value));
        return referenceSvg.appendChild(node);
      });
      const samples = [[...svg.children], reference].map((shapes) => {
        const points: DOMPoint[] = [];
        for (const path of shapes) {
          if (!(path instanceof SVGGeometryElement))
            throw Error("Expected an SVG stroke");
          const length = path.getTotalLength(),
            steps = Math.ceil(length * 5);
          for (let i = 0; i <= steps; i++)
            points.push(path.getPointAtLength((length * i) / steps));
        }
        return points;
      });
      referenceSvg.remove();
      let delta = 0;
      for (const [i, line] of samples.entries()) {
        for (const p of line) {
          let squared = Infinity;
          for (const q of samples[1 - i])
            squared = Math.min(squared, (p.x - q.x) ** 2 + (p.y - q.y) ** 2);
          delta = Math.max(delta, Math.sqrt(squared));
        }
      }
      return { id, delta };
    });
  }, originals);
  for (const { id, delta } of distances)
    assert(
      delta < (["fill", "autoSum", "showFormulas"].includes(id) ? 0.8 : 0.21),
      id + " deviates from Lucide by " + delta,
    );
}
