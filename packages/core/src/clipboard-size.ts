// UTF-8 needs at most three bytes per UTF-16 code unit. Avoid allocating
// encoded buffers for small edits, and reject oversized inputs up front.
export const clipboardLimit = 1024 * 1024;
export function fitsClipboard(text: string) {
  return (
    text.length * 3 <= clipboardLimit ||
    (text.length <= clipboardLimit &&
      new TextEncoder().encode(text).length <= clipboardLimit)
  );
}
