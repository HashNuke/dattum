import type { Suite } from "./grid.js";

/** Origin and redistribution context from the pinned THIRD-PARTY-NOTICES.
 * A generated workbook has no byte-for-byte original spreadsheet to load. */
export const origins = {
  "fast-formula-parser": {
    repo: "LesterLyu/fast-formula-parser",
    license: "MIT",
    generated: "JavaScript test tables",
  },
  gnumeric: {
    repo: "GNOME/gnumeric",
    license: "GPL-2.0-only OR GPL-3.0-only",
    scope: "samples",
    outside: 175,
    xlsx: 3,
    xls: 11,
    fods: 0,
    checksum:
      "f88457fdee0a5a4f42f38477aa892f71ac5c78cc66af6e0e795ef3c191a51596",
  },
  hyperformula: {
    repo: "handsontable/hyperformula",
    license: "GPL-3.0-only",
    generated: "TypeScript interpreter tests",
  },
  ironcalc: {
    repo: "ironcalc/IronCalc",
    license: "MIT OR Apache-2.0",
    scope: "xlsx/tests/calc_tests",
    outside: 0,
    xlsx: 224,
    xls: 0,
    fods: 0,
    checksum:
      "be9cac9747d929a8e2a53f55cd460d711861f8fa5a7836d35ca70585af57f6a9",
  },
  "ironcalc-unit": {
    repo: "ironcalc/IronCalc",
    license: "MIT OR Apache-2.0",
    generated: "Rust unit tests",
  },
  libreoffice: {
    repo: "LibreOffice/core",
    license: "MPL-2.0",
    scope: "sc/qa/unit/data/functions",
    outside: 4,
    xlsx: 0,
    xls: 0,
    fods: 514,
    checksum:
      "86440481f7f96d6badc229afecbded31bd1849706f003aecfcb1badb5eed653e",
  },
  poi: {
    repo: "apache/poi",
    license: "Apache-2.0",
    scope: "test-data/spreadsheet",
    outside: 805,
    xlsx: 3,
    xls: 26,
    fods: 0,
    checksum:
      "224106d5da2c97bcf3b345d498703f8c35e8c855dcd85151748da10010776016",
  },
  univer: {
    repo: "dream-num/univer",
    license: "Apache-2.0",
    generated: "Recorded Vitest calls",
  },
} satisfies Record<
  Suite,
  { repo: string; license: string } & (
    | { generated: string }
    | {
        scope: string;
        outside: number;
        checksum: string;
        xlsx: number;
        xls: number;
        fods: number;
      }
  )
>;
