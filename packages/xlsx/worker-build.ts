import { minifySync } from "rolldown/utils";

/** Compact the completed ES2022 bundle once. Worker URLs are constructed
 * from the string alone, so keep legal notices inside the classic script. */
export function compactWorker(entry: string, script: string) {
  const result = minifySync(entry, script, {
    module: false,
    compress: { target: "es2022" },
    mangle: true,
    codegen: { legalComments: "inline" },
  });
  if (result.errors.length) throw result.errors[0];
  return result.code;
}
