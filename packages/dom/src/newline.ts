/**
 * Return true when the key is reserved for a line break. Stop handling the
 * key in that case. Shift+Enter stays native. Alt, Ctrl and Command use the
 * browser editing command where available to preserve local undo. Supply
 * sync for environments that require a programmatic insertion without an
 * input event. Set multiline to false for typed numbers and booleans.
 */
export function handleLineBreak(
  field: HTMLTextAreaElement,
  event: KeyboardEvent,
  sync: () => void,
  multiline = true,
): boolean {
  if (
    event.key !== "Enter" ||
    event.isComposing ||
    !(event.ctrlKey || event.metaKey || event.shiftKey || event.altKey)
  )
    return false;
  if (multiline && event.shiftKey && !event.ctrlKey && !event.metaKey)
    return true;
  event.preventDefault();
  if (!multiline || field.disabled || field.readOnly) return true;
  const doc = field.ownerDocument;
  // setRangeText alone clears Chromium's undo stack. Only target this editor.
  if (
    doc.activeElement === field &&
    doc.execCommand?.("insertText", false, "\n")
  )
    return true;
  field.setRangeText("\n", field.selectionStart, field.selectionEnd, "end");
  sync();
  return true;
}
