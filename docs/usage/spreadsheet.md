# Work in Spreadsheet

Choose **Spreadsheet** on the playground index. The current workbook
opens at `/spreadsheet/`. On a fresh Sales sheet change C2 from 2 to 4
and press Enter. E2 becomes $18.00 and E10 becomes $99.00. Double-click
E2 to see `=C2*D2` in the cell. Press Escape to leave the formula intact.

## Jump with the name box

Select the address field beside the formula bar. Enter an address and
press Enter. Try these on a fresh Sales workbook.

| Entry          | Result                                                                                          |
| -------------- | ----------------------------------------------------------------------------------------------- |
| `C2` or `$C$2` | Select the Units value 2.                                                                       |
| `Inventory!C2` | Switch to Inventory and select the Reserved value 4.                                            |
| `Sales!D6:B3`  | Return to Sales and select B3 through D6. The box displays `B3:D6` and the keyboard follows B3. |
| `'Sheet 1'!A1` | Go to A1 on Sheet 1 if that sheet exists. Try this after adding a sheet.                        |
| `XFD1048576`   | Jump to the last address without filling intervening cells.                                     |

The box accepts a single address or one rectangle. Letter case and dollar
markers are optional. Quote sheet names containing spaces and double an
apostrophe inside the quotes, as in `'Sam''s Q1'!B5`. Entire rows and
columns are selected with their headers. Pressing Enter on an unchanged
header label preserves the selection.

A bad address leaves the selection and scroll position intact. Correct it,
press Escape or move focus away to cancel. Finish a cell edit or paste review
before navigating. An incoming workbook waits while the box has focus.

The current box is for navigation. Typing `Inventory` alone reports an
unknown name. It cannot yet assign that name to C2 or define a named range.

## Add and find sheets

1. Select C3 on Sales. Click **+** at the bottom left or choose **Insert → Sheet**.
   The new tab opens on A1. Enter `17` and press Enter.
2. Click **All sheets** beside the plus. Type `ven` and press Enter to jump
   to Inventory. Use the arrow keys to pick a match or Escape to cancel.
   Choose the Sales tab to return to C3.
3. Choose **Undo** once to clear 17 and again to remove the added sheet.
   **Redo** twice restores the tab and its value. Creation and editing have
   separate undo steps across the workbook.

A blank workbook already contains Sheet 1, so its next tab is Sheet 2.
Try entering `42` in A1 and `=A1*2` in B1 on Sheet 2. Add another empty
tab and choose **File → Download XLSX**. Both new tabs travel with the file.
Use a calculating spreadsheet to check that B1 displays 84. See
[file exchange](workbooks.md) for the formula and formatting limits.

Finish any edit or paste review and close open tools before adding a sheet.
You can add sheets to Sales or a new workbook up to 128 total, including
hidden sheets. Imported workbooks do not offer **Add sheet**.

## Hide a sheet and bring it back

1. In a fresh Sales workbook select C2, then choose **View → Hide sheet**.
   Inventory becomes active. **All sheets** now lists just Inventory.
   One tab must remain visible. Add a sheet or show Sales to hide Inventory.
2. Choose **View → Hidden sheets**. Type `sal` and press Enter. Sales
   returns to its original position. Select its tab to return to C2.
3. Use **Undo** to hide Sales again, then **Redo** to restore it. Changes
   to visibility leave cell values and formulas in place.

Both actions are also available at the bottom of **All sheets**. Press
Escape to cancel a search. On long lists, use Page Down and Page Up
to move through sets of 50 matches.

Show every sheet before downloading a new workbook. In an
[imported file](workbooks.md#try-a-workbook-with-hidden-sheets), you can
show eligible hidden worksheets and undo that change. The original
download always retains the file's saved visibility.

## Follow an exercise beside the grid

Choose **Go to → Show steps → Start exercise**. Previous and Next change
the instructions. You make each edit with the sheet controls. Opening a
list or formatting tool temporarily replaces the instructions. Close it
to continue at the same step. Finish closes the pane and keeps your
edits. Switching workbooks or visiting another page ends the exercise.

- On an untouched **Sales** sheet change C2 to 4, make it bold and merge
  the total label across A10:D10. Sorting the eight records in A1:G9
  leaves E10 at $99.00.
- In **File → New blank workbook** enter the three orders shown in the
  exercise. Click column A at the start of each row. Use Tab between
  fields and Enter after the last field. In C5 enter `=SUM(C2:C4)`.
  Apply Currency to C2:C5 to see a total of $38.00.
- Try downloading with one conditional rule. After the refusal, undo
  that rule, download at 50% zoom, select A1 and switch to 200%. Widen
  column A and download again. The two copies keep the original row order,
  numbers, merged label and formula. The manually dragged width and zoom
  stay out of both files.

Reopen a copy with **File → Open XLSX** to inspect the saved values and
formula source. This import view omits some styling and layout. The
writer leaves formula results for another spreadsheet application to
calculate. In a calculating spreadsheet try setting Sales C2 to 6 for a
$108.00 total or changing the new sheet's C2 to 9 for a $41.00 total.

## Keep a working copy

**File → New blank workbook** opens an empty sheet alongside Sales.
**File → Open XLSX** reads a local file in a separate workbook. Choose
**File → Switch to Sales workbook** to return. Each workbook has its own
selection, sheet, edit history and [change baseline](changes.md). Undo
works across sheets within a workbook. Finish a draft or paste review
before changing sheets.

**File → All playgrounds** opens the index. **File → Developer demos**
jumps to the examples for developers. Each example has a **Return to
Spreadsheet** link. Use it in the same tab to resume the active workbook,
including a pending cell draft or paste preview. The caret may move.
An import that finishes during a visit waits for you to switch.

Leaving the worksheet closes its panels, dialogs and filtered list. Finish
any edits inside those tools first. Reloading, leaving the site or opening
another tab starts a separate session. Save a copy before leaving. Closing
a workbook discards that workbook's local changes after confirmation.

## What changes the workbook

These controls apply to Sales and new workbooks. Use F10 to reach the menu
bar from an editor, then the arrow keys to navigate. Shift+F10 opens the
selection menu. Escape backs out. Choose **Go to → Show steps** for an
exercise in the current workbook.

| Task                                                                | Where to try it                                                                                                                   | History and file behavior                                                                                                                                                         |
| ------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| [Edit a cell](worksheet-menus.md)                                   | Type to replace, double-click or press F2 to edit. Alt, Ctrl, Command or Shift with Enter inserts a line break in text.           | Commit with Enter or Tab. Undo restores the previous value. The XLSX writer can refuse unsupported text.                                                                          |
| [Select and paste](ranges.md)                                       | Drag a range. Shift+Space selects a row, Ctrl+Space a column. Use **Edit → Copy options** for text or **Edit → Paste** to review. | Copy leaves data alone. Confirmed paste is one undo step. Whole rows can exceed the 10,000-cell limit.                                                                            |
| [Enter a formula](formulas.md)                                      | Start with `=`. Try AutoSum, **Formulas → Trace Precedents** or **Trace Dependents**.                                             | Authored formulas recalculate. Trace Dependents can also review and apply an undoable reference change. The XLSX writer accepts a subset of formulas and can omit cached results. |
| [Format a value](number-formats.md)                                 | Use the toolbar or **Format**. F2 on Sales holds 0.125 and displays 12.5%.                                                        | Undo a format independently of the number. Supported fonts, fills, borders and formats can travel in a fresh XLSX.                                                                |
| [Highlight by value](number-formats.md#conditional-formatting)      | **Format → Conditional formatting**                                                                                               | Each rule change is undoable. Remove all rules before downloading XLSX.                                                                                                           |
| [Change the layout](worksheet-menus.md#insert-rows-and-columns)     | **Insert**, **Edit → Delete rows**, **Merge cells** on the toolbar                                                                | These change the document and its history. Review deletion first. Overlapping content or unsupported reference changes can prevent a write.                                       |
| [Sort and filter](filters.md)                                       | **Data → Sort and filter**                                                                                                        | The list preserves worksheet row order. An edit changes its source cell. Sorting and filters stay out of history and the file.                                                    |
| [Work with records](tables.md)                                      | **Data → Create table**, then **Data → Tables**                                                                                   | Creating a table or adding a record changes the workbook. The writer supports a limited set of table definitions.                                                                 |
| [Summarize records](tables.md#summarize-a-range-or-table)           | **Data → Pivot table**                                                                                                            | Refresh the report after source edits. This view does not add a PivotTable to your download.                                                                                      |
| [Inspect changes](changes.md)                                       | **Edit → Review changes**                                                                                                         | Markers and accepting a baseline are local. Neither saves a file or clears undo.                                                                                                  |
| [Navigate and resize](worksheet-menus.md#change-the-worksheet-view) | **Go to → Go to cell**, **View**, or drag a heading divider                                                                       | Zoom, gridlines, toolbar layout, address and dragged sizes affect the display. They add no undo step or stored dimensions to XLSX.                                                |

**File → Download XLSX** writes a Transitional file. For sheets with or without [named tables](tables.md#workbook-download),
**File → Download Strict XLSX** uses the [Strict vocabulary](workbooks.md#choose-an-xlsx-download).
Both use the current workbook revision. If a local pivot view is open, the worksheet downloads include its source and omit the view. A refused download leaves the working copy available. Correct
the reported issue or undo it before retrying. The spreadsheet stays in
the browser. Load the optional file tools once before working offline.

## Imported workbooks

An [imported XLSX](workbooks.md) has its own File and Edit menus, worksheet
tabs, history, [name box](#jump-with-the-name-box), copy options, change review and resize
handles. Edit scalar values in place. Formula and error cells are
protected. The import displays saved formula results when present and
does not recalculate them after edits.

Choose **Review import**. Downloading the original returns the exact
input bytes without local edits. Choose [Check edited copy](workbooks.md#keep-formatting-when-editing-imported-values)
to keep formatting when changing existing numbers or booleans in eligible
files. Review the retained metadata before downloading. For a data-only
copy, review the omissions and choose a dialect when offered. Check the
result in your spreadsheet application before relying on it.

## Examples with separate data

The task examples under **All playgrounds** use their own files or
sample rows. Under **Developer demos** at `/#developer-demos` you can
experiment with the following integrations. None edits the workbook
you left open.

| Example                                                       | What to try                                                                                                        |
| ------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| Data grid                                                     | Sort a column and edit by stable record ID and field.                                                              |
| [Strict](strict-records.md)                                   | Try a conversion that violates a field type.                                                                       |
| [Collaboration](collaboration.md) and [Presence](presence.md) | Simulate conflicting edits and share selections between local views. A real network transport belongs to the host. |
| [Agent tools](agent-tools.md)                                 | Query sample records and approve a proposed change.                                                                |
| [Embedding](embedding.md) and Presenter                       | Compare plain JavaScript with composed and prebuilt React hosts, or drive two views from one editor.               |
| Benchmarks                                                    | Run a workload on generated data. Use the same settings for each comparison.                                       |
