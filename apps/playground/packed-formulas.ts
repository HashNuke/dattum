import assert from "node:assert/strict";
import { execFileSync } from "node:child_process";
import { mkdirSync, readFileSync, readdirSync, writeFileSync } from "node:fs";
import { join, resolve } from "node:path";

/** Prove that the formula package works by itself with neither React nor DOM types. */
export function checkStandaloneFormulas(dir: string, archive: string) {
  mkdirSync(dir);
  const write = (name: string, text: string) =>
    writeFileSync(join(dir, name), text);
  const run = (cmd: string, args: string[]) =>
    execFileSync(cmd, args, {
      cwd: dir,
      encoding: "utf8",
      stdio: ["ignore", "pipe", "inherit"],
    });
  write(
    "package.json",
    JSON.stringify({ name: "standalone", private: true, type: "module" }),
  );
  write(".npmrc", "@dattum:registry=http://127.0.0.1:1/\n");
  run("npm", [
    "install",
    "--offline",
    "--ignore-scripts",
    "--no-audit",
    "--no-fund",
    archive,
  ]);
  const scope = join(dir, "node_modules/@dattum");
  assert.deepEqual(readdirSync(scope), ["formulas"]);
  const manifest = JSON.parse(
    readFileSync(join(scope, "formulas/package.json"), "utf8"),
  );
  for (const field of [
    "dependencies",
    "peerDependencies",
    "optionalDependencies",
  ])
    assert.deepEqual(Object.keys(manifest[field] ?? {}), []);
  // Run the same first example npm users see.
  const guide = readFileSync(join(scope, "formulas/README.md"), "utf8");
  const example = guide.replace(/\r\n/g, "\n").match(/```js\n([\s\S]*?)\n```/);
  assert(example);
  write("example.mjs", example[1]);
  assert.match(run(process.execPath, ["example.mjs"]), /^9 /);
  write(
    "standalone.mjs",
    `
    import assert from "node:assert/strict";
    import {createFormulaEngine,createFormulaSheet,copyFormula} from "@dattum/formulas";
    import {parseReference} from "@dattum/formulas/operations";
    const source=createFormulaSheet({id:"s",name:"Sales",cells:[
      {row:0,column:0,value:3}, {row:0,column:1,value:{formula:"SUM(A:A)"}}
    ]});
    const calc=createFormulaEngine({revision:0,sheets:[source]});
    assert.equal(calc.read({sheetId:"s",row:0,column:1}),3);
    assert.equal(copyFormula("$A1+B$2",{row:1,column:1}),"$A2+C$2");
    assert.equal(parseReference("A1").first.row,0);
    calc.dispose();
    await assert.rejects(import("@dattum/formulas/dist/index.mjs"),{code:"ERR_PACKAGE_PATH_NOT_EXPORTED"});
  `,
  );
  run(process.execPath, ["standalone.mjs"]);
  write(
    "consumer.ts",
    `
    import {createFormulaEngine, createFormulaSheet, type FormulaSource, type Scalar} from "@dattum/formulas";
    import {parseReference} from "@dattum/formulas/operations";
    const sheet=createFormulaSheet({id:"s",name:"Stock"});
    const snapshot={revision:0,sheets:[sheet]};
    const source:FormulaSource={getSnapshot:()=>snapshot,subscribe:()=>()=>{}};
    const engine=createFormulaEngine(source);
    const value:Scalar|undefined=engine.read({row:0,column:0,sheetId:"s"});
    engine.dependencies().dependents({sheetId:"s",area:"A1",revision:0,limit:10});
    parseReference("A1");
    engine.dispose();`,
  );
  for (const mode of ["NodeNext", "Bundler"]) {
    write(
      "tsconfig.json",
      JSON.stringify({
        compilerOptions: {
          strict: true,
          noEmit: true,
          skipLibCheck: false,
          moduleResolution: mode,
          module: mode === "NodeNext" ? mode : "ESNext",
          target: "ES2022",
          types: [],
          lib: ["ES2022"],
        },
        files: ["consumer.ts"],
      }),
    );
    execFileSync(
      process.execPath,
      [resolve("node_modules/typescript/bin/tsc"), "-p", "."],
      { cwd: dir, stdio: "inherit" },
    );
  }
  console.log(
    "Standalone calculation, guide and declarations passed in NodeNext and Bundler without DOM types.",
  );
}
