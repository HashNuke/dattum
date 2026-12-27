import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { build } from "esbuild";

/** Prove a packed standalone consumer can omit the other model's commands. */
export async function checkCommands(dir: string) {
  const sheet = `
  import {createSpreadsheet, SET_CELL_COMMAND} from "@dattum/core";
  const editor=createSpreadsheet();
  if(!editor.dispatchCommand(SET_CELL_COMMAND,{row:0,column:0,value:"Tea"})||
    editor.getState().data.cells.A1!=="Tea")throw Error("Standalone cell");
 `;
  const table = `
  import {createDataGrid, SET_FIELD_COMMAND} from "@dattum/core";
  const editor=createDataGrid({columns:[{field:"name",title:"Name"}],rows:[{id:"a",name:"Tea"}]});
  if(!editor.dispatchCommand(SET_FIELD_COMMAND,{id:"a",field:"name",value:"Apple"})||
    editor.getState().data.rows[0].name!=="Apple")throw Error("Record field");
 `;
  for (const [contents, unused] of [
    [sheet, /"setField"|"setTypedField"|"resetSort"|"sort"/],
    [table, /"setCell"/],
  ] as const) {
    const built = await build({
      stdin: { contents, resolveDir: dir },
      bundle: true,
      minify: true,
      write: false,
      format: "esm",
    });
    const text = built.outputFiles[0].text;
    execFileSync(process.execPath, ["--input-type=module"], { input: text });
    assert(
      !unused.test(text),
      "Unrelated model commands in the " +
        (contents === sheet ? "sheet" : "record") +
        " consumer",
    );
  }
}
