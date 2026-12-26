import { useLayoutEffect, useRef } from "react";
import { WorksheetPane } from "./WorksheetPane";
import "./workbook-exercise.css";

type Step = {
  title: string;
  directions: string[];
  check: string;
  data?: string[][];
};

/** Both exercises use the normal sheet commands. Moving between steps
 * only changes the instructions and never modifies a workbook. */
function finish(sales: boolean): Step[] {
  return [
    {
      title: "Sort the list",
      directions: [
        "Choose Data → Sort and filter. Enter " +
          (sales ? "A1:G9" : "A1:C4") +
          " so the total stays outside the list.",
        "Check First row has headers and open the list. Click Units twice.",
      ],
      check:
        (sales
          ? "Rows 2 and 6 lead with 4 units."
          : "Coffee leads with 4 units.") +
        " Choose Back to sheet. Tea still comes first.",
    },
    {
      title: "Recover a download",
      directions: [
        "Select " +
          (sales ? "C2:C9" : "B2:B4") +
          ". Choose Format → Conditional formatting.",
        "Enter " +
          (sales ? "C2" : "B2") +
          ">=3 and choose Add rule. Close the pane and try File → Download XLSX.",
      ],
      check:
        "The file writer refuses the rule. Choose Undo once to remove the highlights. Your values stay put.",
    },
    {
      title: "Compare two copies",
      directions: [
        "Choose View → Zoom 50%, then File → Download XLSX.",
        "Select A1. Zoom to 200% and widen column A by dragging its right edge. Download again.",
        "Return to 100%. Choose Finish and use File → Open XLSX to check a copy.",
      ],
      check:
        "Both files keep the same data and formulas. Zoom and dragged widths stay in this view. Open in a calculating spreadsheet to see the total.",
    },
  ];
}

export const exercises: Record<"sales" | "blank", Step[]> = {
  sales: [
    {
      title: "Change a sale",
      directions: [
        "Start on Sales with 2 in C2 and $90.00 in E10. For an untouched copy, open Spreadsheet in a new tab.",
        "Change C2 to 4 and press Enter. Click E2 to see =C2*D2.",
      ],
      check: "The order now costs $18.00 and E10 shows $99.00.",
    },
    {
      title: "Style the total",
      directions: [
        "Select C2 and choose Bold to mark the new quantity.",
        "Click A10 and Shift+click D10. Choose Merge cells on the toolbar.",
      ],
      check: "Total spans A10:D10. The amount next to it stays $99.00.",
    },
    ...finish(true),
  ],
  blank: [
    {
      title: "Enter three orders",
      directions: [
        "Click A1. Press Tab between values and Enter after Amount. Click A2 to start the next row. Repeat from A3 and A4.",
      ],
      data: [
        ["Product", "Units", "Amount"],
        ["Tea", "2", "6"],
        ["Coffee", "4", "20"],
        ["Cocoa", "3", "12"],
      ],
      check:
        "C4 contains 12. If you need a fresh sheet, choose File → New blank workbook and start the exercise there.",
    },
    {
      title: "Style the total",
      directions: [
        "Type Total in A5. In C5 enter =SUM(C2:C4).",
        "Select C2:C5 and choose Currency. Select C5 alone and choose Bold.",
        "Click A5 and Shift+click B5. Choose Merge cells on the toolbar.",
      ],
      check: "Total spans A5:B5. C5 shows $38.00.",
    },
    ...finish(false),
  ],
};

export function ExerciseStep({ step }: { step: Step }) {
  return (
    <>
      <h3 tabIndex={-1}>{step.title}</h3>
      <ol>
        {step.directions.map((direction) => (
          <li key={direction}>{direction}</li>
        ))}
      </ol>
      {step.data && (
        <table aria-label="Orders to enter">
          <thead>
            <tr>
              {step.data[0].map((label) => (
                <th key={label} scope="col">
                  {label}
                </th>
              ))}
            </tr>
          </thead>
          <tbody>
            {step.data.slice(1).map((row) => (
              <tr key={row[0]}>
                {row.map((value, i) => (
                  <td key={i}>{value}</td>
                ))}
              </tr>
            ))}
          </tbody>
        </table>
      )}
      <p>{step.check}</p>
    </>
  );
}

/** The parent remembers the step while a list or another pane takes its place. */
export function WorkbookExercise({
  sales,
  index,
  move,
  close,
}: {
  sales: boolean;
  index: number;
  move: (index: number) => void;
  close: () => void;
}) {
  const steps = sales ? exercises.sales : exercises.blank;
  const last = index === steps.length - 1;
  const content = useRef<HTMLDivElement>(null);
  useLayoutEffect(() => {
    // A previous or next button can move offscreen after paging on a phone.
    // Announce the new heading and restart the panel at its top.
    content.current?.querySelector("h3")?.focus({ preventScroll: true });
    const scroller = content.current?.parentElement;
    if (scroller) scroller.scrollTop = 0;
  }, [index]);
  return (
    <WorksheetPane title="Workbook exercise" close={close}>
      <div className="workbook-exercise" ref={content}>
        <div>
          <span>
            Step {index + 1} of {steps.length}
          </span>
          <ExerciseStep step={steps[index]} />
        </div>
        <div className="pane-actions">
          <button
            type="button"
            disabled={index === 0}
            onClick={() => move(index - 1)}
          >
            Previous
          </button>
          <button
            type="button"
            className="pane-primary"
            onClick={() => (last ? close() : move(index + 1))}
          >
            {last ? "Finish" : "Next"}
          </button>
        </div>
      </div>
    </WorksheetPane>
  );
}
