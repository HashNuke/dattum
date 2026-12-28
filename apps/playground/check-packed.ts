import {
  archiveIntegrity,
  checkArchiveFiles,
  retainArchives,
} from "./packed-archives.js";
import { checkStandaloneFormulas } from "./packed-formulas.js";
import { checkSheets } from "./packed-sheets.js";
import { checkHomeIcons } from "./packed-icons.js";
import { checkInspection } from "./packed-inspection.js";
import { checkRecovery } from "./packed-recovery.js";
import { checkWorkbookHosts } from "./packed-workbook.js";
import { checkView } from "./packed-view.js";
import { checkDensity } from "./packed-density.js";
import { checkToolbar } from "./packed-toolbar.js";
import { execFileSync } from "node:child_process";
import {
  cpSync,
  readFileSync,
  mkdtempSync,
  rmSync,
  writeFileSync,
  mkdirSync,
  realpathSync,
} from "node:fs";
import { join, resolve } from "node:path";
import { tmpdir } from "node:os";
import { gzipSync } from "node:zlib";

import assert from "node:assert/strict";
import { chromium, type Browser } from "playwright";
import { build } from "esbuild";
import { checkCommands } from "./packed-commands.js";
import { checkHighlights } from "./packed-highlights.js";
import { exerciseHost } from "./embed-scenario.js";

const root = mkdtempSync(join(tmpdir(), "dattum-pack-"));
const names = ["core", "dom", "formulas", "react", "xlsx"];
function run(cwd: string, cmd: string, args: string[]) {
  return execFileSync(cmd, args, {
    cwd,
    encoding: "utf8",
    stdio: ["ignore", "pipe", "inherit"],
  });
}
function pack() {
  return names.map((name) => {
    const packed = JSON.parse(
      run(resolve("packages", name), "npm", [
        "pack",
        "--ignore-scripts",
        "--json",
        "--pack-destination",
        root,
      ]),
    );
    const data = packed[0] ?? packed["@dattum/" + name];
    const manifest = JSON.parse(
      readFileSync(resolve("packages", name, "package.json"), "utf8"),
    );
    assert.equal(data.name, "@dattum/" + name);
    assert.equal(data.version, manifest.version);
    const required = [
      "package.json",
      "README.md",
      "CHANGELOG.md",
      "LICENSE",
      "NOTICE",
      "dist/index.mjs",
      "dist/index.d.mts",
      ...(name === "formulas"
        ? ["dist/operations.d.mts", "dist/operations.mjs"]
        : []),
      ...(name === "xlsx"
        ? [
            "dist/inspect.d.mts",
            "dist/inspect.mjs",
            "dist/preserve.mjs",
            "dist/preserve.d.mts",
            "THIRD_PARTY_NOTICES",
          ]
        : []),
      ...(name === "dom"
        ? [
            "style.css",
            "formula.css",
            "toolbar.css",
            "compact.css",
            "sheets.css",
            "name-box.css",
            "view.css",
            "THIRD_PARTY_NOTICES",
          ]
        : []),
    ];
    const paths: string[] = data.files.map(
      (file: { path: string }) => file.path,
    );
    checkArchiveFiles(required, paths, (file) =>
      readFileSync(resolve("packages", name, file), "utf8"),
    );
    const path = join(root, data.filename),
      integrity = archiveIntegrity(path);
    assert.equal(
      integrity,
      data.integrity,
      name + " archive integrity mismatch",
    );
    return { path, integrity };
  });
}
function instance(dir: string) {
  const scope = join(dir, "node_modules/@dattum");
  for (const shared of ["core", "formulas"]) {
    const locate = (cwd: string) =>
      run(cwd, process.execPath, [
        "--input-type=module",
        "-e",
        'console.log(import.meta.resolve("@dattum/' + shared + '"))',
      ]).trim();
    const expected = locate(dir);
    for (const name of names) {
      const folder = realpathSync(join(scope, name));
      assert(folder.startsWith(join(dir, "node_modules")));
      assert.equal(
        locate(join(folder, "dist")),
        expected,
        "Duplicate " + shared,
      );
    }
    const parent = join(scope, shared === "core" ? "dom" : "core");
    const duplicate = join(parent, "node_modules/@dattum", shared);
    cpSync(join(scope, shared), duplicate, { recursive: true });
    try {
      assert.notEqual(
        locate(join(parent, "dist")),
        expected,
        "Duplicate " + shared + " fixture undetected",
      );
    } finally {
      rmSync(duplicate, { recursive: true });
    }
  }
}
function install(dir: string, major: number, tarballs: string[]) {
  mkdirSync(dir);
  writeFileSync(
    join(dir, "package.json"),
    JSON.stringify({ name: "consumer", type: "module", private: true }),
  );
  // Keep Dattum dependencies local, including any transitive fallback.
  writeFileSync(join(dir, ".npmrc"), "@dattum:registry=http://127.0.0.1:1/\n");
  const v =
    major === 18
      ? ["18.3.1", "18.3.33", "18.3.7"]
      : ["19.3.1", "19.3.4", "19.3.0"];
  run(dir, "npm", [
    "install",
    "--prefer-offline",
    "--ignore-scripts",
    "--no-audit",
    "--no-fund",
    "--fetch-retries=1",
    ...tarballs,
    "react@" + v[0],
    "react-dom@" + v[0],
    "@types/react@" + v[1],
    "@types/react-dom@" + v[2],
  ]);
  function version(folder: string): string {
    return JSON.parse(readFileSync(join(folder, "package.json"), "utf8"))
      .version;
  }
  const packages: Record<string, string> = {
    react: v[0],
    "react-dom": v[0],
    "@types/react": v[1],
    "@types/react-dom": v[2],
  };
  for (const name of names)
    packages["@dattum/" + name] = version(resolve("packages", name));
  for (const [name, expected] of Object.entries(packages))
    assert.equal(
      version(join(dir, "node_modules", name)),
      expected,
      name + " version mismatch",
    );
  const installed = version(join(dir, "node_modules", "react"));
  cpSync(resolve("apps/playground/src/hosts"), join(dir, "hosts"), {
    recursive: true,
  });
  writeFileSync(
    join(dir, "headless.mjs"),
    `
 import assert from "node:assert/strict";
 import {createSpreadsheet,SET_CELL_COMMAND,readCell,parseFormula} from "@dattum/core";
 import {parseFormula as standalone} from "@dattum/formulas";
 assert.equal(parseFormula, standalone);
 import {mountWorksheet} from "@dattum/dom";
 import {WorkbookSheet} from "@dattum/react";
 import {exportXlsx,XlsxError} from "@dattum/xlsx";
 import {inspectXlsx,XlsxError as InspectError} from "@dattum/xlsx/inspect";
 import {preparePreservedXlsx,XlsxError as PreserveError} from "@dattum/xlsx/preserve";
 assert(preparePreservedXlsx && PreserveError===XlsxError);
 assert(mountWorksheet && WorkbookSheet && exportXlsx && inspectXlsx && InspectError===XlsxError);
 import {createWorkbook,restoreWorkbook,withImportedTable,readTableSnapshot} from "@dattum/core";
 const incoming=structuredClone(createWorkbook([{id:"s",name:"Sales",cells:[
   {row:0,column:0,value:"Units"},{row:0,column:1,value:"Double"},
   {row:1,column:0,value:3},{row:1,column:1,value:{formula:"A2*2",cached:42}}
 ]}]));
 const copy=restoreWorkbook(incoming);
 const bound=withImportedTable(copy,{name:"SalesData",sheetId:"s",row:0,column:0,rows:2,columns:2});
 assert.equal(bound.sheets,copy.sheets);
 const sale=readTableSnapshot(bound,"SalesData");
 assert.deepEqual(sale.records,[{id:"SalesData:0:1",row:1,values:[3,6]}]);
 assert.equal(sale.revision,0);
 assert(Object.isFrozen(sale.records[0].values));
 const e=createSpreadsheet();const at={row:0,column:0};
 assert(e.dispatchCommand(SET_CELL_COMMAND,{...at,value:"Tea"}));
 assert.equal(readCell(e.getState(),at),"Tea");
 `,
  );
  run(dir, process.execPath, ["headless.mjs"]);
  const types = resolve("node_modules/typescript/bin/tsc");
  writeFileSync(
    join(dir, "styles.d.ts"),
    'declare module "@dattum/dom/style.css";',
  );
  writeFileSync(
    join(dir, "consumer.ts"),
    `import {importXlsx,exportXlsx,type ExportOptions,type ImportOptions,type XlsxDialect} from "@dattum/xlsx";
    import {createWorkbook,storedCells,visibleSheets,fontTools,type SheetVisibility,type Workbook,type Worksheet} from "@dattum/core";
    import {restoreWorkbook,withImportedTable,readTableSnapshot,type TableDefinition,type TableSnapshot} from "@dattum/core";
    export function readImported(book:Workbook,definition:TableDefinition):TableSnapshot{
      const checked:Workbook=restoreWorkbook(book);
      const table=readTableSnapshot(withImportedTable(checked,definition),definition.name);
      // @ts-expect-error Snapshot data cannot be mutated to edit the workbook.
      table.records[0].values[0]=42;
      return table;
    }
    export const restore=(book:Workbook) => createWorkbook(book.sheets.map(s=>({
      id:s.id,name:s.name,visibility:s.visibility,cells:storedCells(s)
    })),book.dateSystem,book.formats);
    export const visible=(sheet:Worksheet):Worksheet=>({...sheet,visibility:undefined});
    export const list=(book:Workbook):readonly Worksheet[]=>visibleSheets(book);
    // @ts-expect-error The exact worksheet state is veryHidden.
    export const state:SheetVisibility="veryhidden";
    import {createAuthoredWorkbook,createRestorableWorkbook,SheetVisibilityError,type SheetVisibilityActions} from "@dattum/core";
    import {createRestorableXlsx,type XlsxImport} from "@dattum/xlsx";
    export function actions(workbook:Workbook,input:XlsxImport){
      const book=createAuthoredWorkbook({source:"new",workbook,sheets:true,formulas:true,visibility:true});
      const added=book.sheets.add(book.editor.getChangeRevision());
      const receipt=book.visibility.hide(added.revision,added.sheetId);
      const grant:SheetVisibilityActions=book.visibility;
      grant.show(receipt.revision,receipt.sheetId);
      const standalone=createAuthoredWorkbook({source:"new",workbook,visibility:true});
      standalone.visibility.hide(0,"report");
      // @ts-expect-error Visibility alone does not grant trusted formula entry.
      standalone.entry.applyFormula;
      // @ts-expect-error A creation capability does not imply Hide.
      createAuthoredWorkbook({source:"new",workbook,sheets:true}).visibility.hide(0,"report");
      const file=createRestorableXlsx(input);
      const imported=createRestorableWorkbook({source:"unprotected-import",workbook});
      for (const session of [file,imported]){
        const {revision}=session.visibility.getSnapshot();
        const [target]=session.visibility.listHidden();
        if(target)session.visibility.show(revision,target.id);
      }
      // Check the two surfaces separately. A union can conceal a permission.
      // @ts-expect-error The built-in file session cannot hide sheets.
      file.visibility.hide;
      // @ts-expect-error A custom codec cannot hide sheets either.
      imported.visibility.hide;
      // @ts-expect-error The built-in file session has no entry grant.
      file.entry;
      // @ts-expect-error The custom session has no entry grant.
      imported.entry;
      // @ts-expect-error A workbook snapshot is not the import result.
      createRestorableXlsx(workbook);
      return (e:unknown)=>e instanceof SheetVisibilityError?e.code:undefined;
    }
    export const include: ImportOptions={includeHiddenSheets:true};
    export const openHidden=(bytes:ArrayBuffer)=>importXlsx(bytes,include);
    // @ts-expect-error Opening a workbook with hidden data requires an explicit boolean.
    export const badImport:ImportOptions={includeHiddenSheets:"true"};
    // @ts-expect-error Including hidden sheets requires a new authored source.
    export const badCopy:ExportOptions={mode:"data-only",blocked:[],includeHiddenSheets:true};
    import {reviewXlsxExport,type XlsxExportReview} from "@dattum/xlsx";
    export const review=(book:Workbook):Promise<XlsxExportReview> =>
      reviewXlsxExport(book,{mode:"formatted",source:"new",blocked:[],includeHiddenSheets:true});
    export function describe({openingSheet,hidden,veryHidden}:XlsxExportReview):[string,number,number]{
      return [openingSheet,hidden,veryHidden];
    }
    export const withHidden=(book:Workbook,mode:"data-only"|"formatted",flag?:boolean)=>
      exportXlsx(book,{mode,blocked:[],source:"new",includeHiddenSheets:flag});
    export const ordinary:ExportOptions={mode:"data-only",blocked:[],includeHiddenSheets:undefined};
    export const refuseHidden:ExportOptions={mode:"data-only",blocked:[],includeHiddenSheets:false};
    // @ts-expect-error Including hidden sheets requires a boolean.
    export const invalidFlag:ExportOptions={mode:"formatted",source:"new",blocked:[],includeHiddenSheets:"true"};
    // @ts-expect-error A formatted copy always requires a newly authored source.
    export const missingSource:ExportOptions={mode:"formatted",blocked:[],includeHiddenSheets:true};
    export const target:XlsxDialect="strict";
    export const copy:ExportOptions={mode:"data-only",blocked:[],dialect:target};
    export const opening=(data: Awaited<ReturnType<typeof importXlsx>>)=>
      exportXlsx(data.workbook,{mode:"data-only",blocked:data.blocked,activeSheetId:data.activeSheetId});
    // @ts-expect-error Use a worksheet ID, never a numeric position.
    export const position:ExportOptions={mode:"data-only",blocked:[],activeSheetId:1};
    export const fresh:ExportOptions={mode:"formatted",source:"new",blocked:[],dialect:"transitional"};
    // @ts-expect-error Only the two supported target vocabularies are accepted.
    export const invalid:ExportOptions={mode:"data-only",blocked:[],dialect:"default"};
    export const write=exportXlsx;
    import {inspectXlsx,type XlsxConnection,type XlsxZip64} from "@dattum/xlsx/inspect";
    export async function root(bytes:ArrayBuffer):Promise<readonly XlsxConnection[]>{
      const data=await inspectXlsx(bytes);
      const storage:XlsxZip64|undefined=data.zip64;
      if(storage)console.log(storage.directory,storage.entries);
      return data.connections("package","outgoing");
    }
    import {preparePreservedXlsx,type XlsxPreservationReason,type XlsxPreservationResult} from "@dattum/xlsx/preserve";
    export async function preserve(bytes:ArrayBuffer, book:Workbook):Promise<ArrayBuffer | XlsxPreservationReason | undefined>{
      const result:XlsxPreservationResult = await preparePreservedXlsx(bytes,book);
      if(result.status==="ready"){
        const retained:number | undefined=result.retainedSheetDimensions;
        if(retained!==undefined && retained<1) throw Error("No saved ranges verified");
        return result.bytes;
      }
      // @ts-expect-error Only verified, ready copies can report retained ranges.
      result.retainedSheetDimensions;
      // @ts-expect-error Neither a refusal nor an unchanged outcome exposes bytes.
      result.bytes;
      if(result.status==="refused") return result.reason;
    }
    export const read=importXlsx;
    const args:Parameters<typeof fontTools>=[];
    const fonts:ReturnType<typeof fontTools>=fontTools(...args);
    export const labels=fonts.commands.map(c=>c.choices[0].label);`,
  );
  for (const mode of ["NodeNext", "Bundler"]) {
    const config = {
      compilerOptions: {
        strict: true,
        exactOptionalPropertyTypes: true,
        allowJs: true,
        checkJs: true,
        noEmit: true,
        skipLibCheck: false,
        moduleResolution: mode,
        module: mode === "NodeNext" ? mode : "ESNext",
        target: "ES2022",
      },
      include: ["hosts", "styles.d.ts", "consumer.ts"],
    };
    writeFileSync(join(dir, "tsconfig.json"), JSON.stringify(config));
    execFileSync(process.execPath, [types, "-p", "."], {
      cwd: dir,
      stdio: "inherit",
    });
  }
  console.log(
    "Installed React",
    installed,
    "with local Dattum tarballs. Checked NodeNext and Bundler.",
  );
}
async function browserFixture(
  browser: Browser,
  dir: string,
  kind: string,
  major: number,
) {
  const full = kind === "full";
  const compatibility = kind === "plain-overload";
  const plain = kind === "plain" || compatibility;
  if (compatibility) {
    // Change only the constructor in a temporary copy. Keep the same grid,
    // validation, command configuration and offline interaction script.
    const setup = readFileSync(join(dir, "hosts/setup.js"), "utf8");
    const overload = setup.replace(
      /(import\s*\{[^}]*?)\bcreateWorkbookEditor\b/,
      "$1createSpreadsheet",
    );
    assert.notEqual(setup, overload);
    writeFileSync(
      join(dir, "hosts/overload.js"),
      overload +
        "\nfunction createWorkbookEditor(workbook) { return createSpreadsheet({workbook}); }",
    );
  }
  const source = `
 import {mount} from "./hosts/${plain ? "plain" : full ? "prebuilt" : kind}.js"
 import {sample,configuration} from "./hosts/${compatibility ? "overload" : "setup"}.js"
 const root=document.querySelector("[data-embed]")
 let active=0,cleanup;
 function start(e){
 const editor={...e,subscribe(fn){const off=e.subscribe(fn);active++;return ()=>{active--;off()}}};
 cleanup=mount(root,editor,configuration(editor,${!plain}))
 }
 function stop(){cleanup();if(active||root.childElementCount)throw Error("Leaked host")}
 let editor=sample()
 start(editor)
 document.getElementById("again").onclick=()=>{stop();start(editor)}
 document.getElementById("swap").onclick=()=>{stop();editor=sample("Mint");start(editor)}
 document.getElementById("stop").onclick=stop
 ${
   full
     ? `import {exportXlsx,importXlsx} from "@dattum/xlsx";
 document.getElementById("file").onclick=async()=>{
 for(const dialect of ["strict",undefined]){
  const bytes=await exportXlsx(editor.getWorkbook(),{mode:"formatted",source:"new",blocked:[],dialect});
  const result=await importXlsx(bytes);
  if(result.workbook.sheets[0].name!=="Inventory"||result.dialect!==(dialect??"transitional"))throw Error("Wrong workbook or dialect")
 }
 document.getElementById("file").textContent="Reopened"
 }`
     : ""
 }
 `;
  const entry = join(dir, "index.js");
  writeFileSync(entry, source);
  const result = await build({
    entryPoints: [entry],
    outfile: join(dir, "dist/host.js"),
    bundle: true,
    format: "esm",
    minify: true,
    write: false,
    metafile: true,
    define: { "process.env.NODE_ENV": '"production"' },
  });
  const inputs = Object.keys(result.metafile.inputs);
  assert.equal(
    inputs.some((f) => /@dattum\/xlsx|fflate|saxes/.test(f)),
    full,
  );
  if (plain) assert(!inputs.some((f) => f.includes("/react")));
  const outputs: Record<string, string> = {};
  const sizes: Record<string, number> = {};
  for (const file of result.outputFiles) {
    const ext = file.path.endsWith(".css") ? "css" : "js";
    outputs[ext] = file.text;
    sizes[ext] = file.contents.length;
    sizes[ext + "Gzip"] = gzipSync(file.contents).length;
  }
  if (plain) {
    // Default copy needs displayed TSV and CSV only. Keep the optional
    // exporters and the formula-specific text history off this path.
    for (const marker of ["<table>", "&quot;", "historyRedo", "dattum-syntax"])
      assert(
        !outputs.js.includes(marker),
        "Unexpected optional code " + marker,
      );
  }
  // Initial compressed limits allow about 10% above the reference on each runtime.
  const ceiling = plain
    ? 32000
    : (major === 18 ? 83000 : 109000) + (full ? 52000 : 0);
  assert(
    sizes.jsGzip <= ceiling && sizes.cssGzip <= 3200,
    JSON.stringify({ kind, sizes, ceiling }),
  );
  assert(!/WebSocket\(|RTCPeerConnection\(/.test(outputs.js));
  const page = await browser.newPage();
  try {
    const errors: string[] = [];
    page.on("pageerror", (e) => errors.push(e.message));
    page.on("console", (m) => {
      if (m.type() === "error") errors.push(m.text());
    });
    page.setDefaultTimeout(3000);
    const requests: string[] = [];
    page.on("request", (r) => {
      if (/^https?:/.test(r.url())) requests.push(new URL(r.url()).pathname);
    });
    await page.route("https://example.test/**", (route) => {
      const path = new URL(route.request().url()).pathname;
      if (path === "/host.js")
        return route.fulfill({
          contentType: "text/javascript",
          body: outputs.js,
        });
      if (path === "/host.css")
        return route.fulfill({ contentType: "text/css", body: outputs.css });
      if (path !== "/") return route.abort();
      return route.fulfill({
        contentType: "text/html",
        body: '<!doctype html><html lang="en"><title>Consumer</title><link rel="stylesheet" href="/host.css"><button id="again">Remount</button><button id="swap">Switch document</button><button id="stop">Unmount</button><button id="file">File</button><div data-embed></div><script type="module" src="/host.js"></script></html>',
      });
    });
    await page.goto("https://example.test/");
    const firstEdit = await exerciseHost(page);
    if (kind === "plain") {
      await checkHomeIcons(page);
      // Match the chevron in the packaged CSS without restyling a host's
      // unrelated fields, list boxes or multiselects.
      const fields = await page.evaluate(() => {
        const host = document.createElement("div");
        const select = host.appendChild(document.createElement("select"));
        document.body.append(host);
        const outside = getComputedStyle(select).backgroundImage;
        host.className = "dattum-controls";
        const inside = getComputedStyle(select).backgroundImage;
        select.multiple = true;
        const multiple = getComputedStyle(select).backgroundImage;
        select.multiple = false;
        select.size = 3;
        const list = getComputedStyle(select).backgroundImage;
        host.remove();
        return { outside, inside, multiple, list };
      });
      assert.match(fields.inside, /svg/);
      assert.equal(fields.outside, "none");
      assert.equal(fields.multiple, "none");
      assert.equal(fields.list, "none");
    }
    // Exercise the default menu projection on each installed package.
    await page.evaluate(() => {
      Object.defineProperty(navigator, "clipboard", {
        value: {
          async writeText(text: string) {
            document.body.dataset.copied = text;
          },
        },
      });
    });
    const first = page.locator("td").first();
    await first.click();
    await page.keyboard.press("Shift+ArrowRight");
    for (const [command, text] of [
      ["Copy", "Mint\t"],
      ["Copy as CSV", "Mint,"],
    ]) {
      await page.getByRole("menuitem", { name: "Edit", exact: true }).click();
      await page.getByRole("menuitem", { name: command, exact: true }).click();
      assert.equal(
        await page.locator("body").getAttribute("data-copied"),
        text,
      );
    }
    await first.click();
    await page.keyboard.press("Shift+Space");
    const row = page.getByRole("rowheader", { name: "1", exact: true });
    assert.equal(await row.getAttribute("aria-selected"), "true");
    await page.keyboard.press("Shift+ArrowDown");
    assert.equal(
      await page.locator('tbody th[aria-selected="true"]').count(),
      2,
    );
    await page.keyboard.press("Escape");
    await page.getByRole("rowheader", { name: "2", exact: true }).click();
    assert.equal(
      await page.locator(".dattum-value-bar strong").innerText(),
      "2:2",
    );
    await first.click();
    await page.keyboard.press("Control+Space");
    const denied = await first.evaluate((cell) => {
      let blocked = false;
      const data = new DataTransfer();
      cell.closest("table")!.addEventListener(
        "dattum-copy-error",
        () => {
          blocked = true;
        },
        { once: true },
      );
      cell.dispatchEvent(
        new ClipboardEvent("copy", {
          bubbles: true,
          cancelable: true,
          clipboardData: data,
        }),
      );
      return { blocked, bytes: data.getData("text/plain").length };
    });
    assert.deepEqual(denied, { blocked: true, bytes: 0 });
    await page.keyboard.press("Escape");
    if (full) {
      await page.context().setOffline(true);
      await page.locator("#file").click();
      await page.getByText("Reopened").waitFor();
    }
    assert.deepEqual(requests.sort(), ["/", "/host.css", "/host.js"]);
    console.log(
      JSON.stringify({
        scenario: "embed.load",
        kind,
        major,
        chromium: browser.version(),
        node: process.version,
        requests,
        sizes,
        firstEditMs: firstEdit,
        memory: null,
      }),
    );
    await page.getByText("Unmount", { exact: true }).click();
    assert.equal(await page.locator("[data-embed] table").count(), 0);
    assert.deepEqual(errors, []);
  } finally {
    await page.close();
  }
}
try {
  const archives = pack();
  const tarballs = archives.map((archive) => archive.path);
  checkStandaloneFormulas(
    join(root, "standalone"),
    tarballs[names.indexOf("formulas")],
  );
  const browser = await chromium.launch({
    executablePath: process.env.DATTUM_CHROMIUM,
  });
  try {
    for (const major of [18, 19]) {
      const dir = join(root, "consumer-" + major);
      install(dir, major, tarballs);
      instance(dir);
      if (major === 19) {
        await checkInspection(browser, dir);
        await checkRecovery(browser, dir);
      }
      await checkCommands(dir);
      await checkHighlights(browser, dir);
      await checkToolbar(browser, dir);
      await checkSheets(browser, dir);
      await checkDensity(browser, dir);
      await checkView(browser, dir);
      await checkWorkbookHosts(browser, dir, major);
      for (const kind of [
        "plain",
        "plain-overload",
        "composed",
        "prebuilt",
        "full",
      ])
        await browserFixture(browser, dir, kind, major);
    }
  } finally {
    await browser.close();
  }
  const output = process.env.DATTUM_PACK_DIR;
  if (output) {
    retainArchives(output, archives);
    console.log("Verified archives saved to", output);
  }
} finally {
  rmSync(root, { recursive: true, force: true });
}
