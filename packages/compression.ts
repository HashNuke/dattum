// Keep module and identifier names readable. Compress expressions in both
// parts of a plain JS embed, leaving final minification to the host.
export const minify = {
  compress: true,
  mangle: false,
  codegen: { removeWhitespace: false, legalComments: "inline" },
} as const;
