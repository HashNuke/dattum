// Syntax coloring and caret measurement must break lines at the same
// positions as the native editor, including custom fonts and tab stops.
export function copyTextMetrics(
  style: CSSStyleDeclaration,
  css: CSSStyleDeclaration,
) {
  for (const key of [
    "font",
    "font-kerning",
    "font-variant",
    "line-height",
    "text-align",
    "text-transform",
    "text-indent",
    "direction",
    "tab-size",
    "letter-spacing",
    "word-spacing",
    "white-space",
    "overflow-wrap",
    "word-break",
    "padding",
    "border-width",
    "border-radius",
  ]) {
    css.setProperty(key, style.getPropertyValue(key));
  }
}
