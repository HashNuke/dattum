/** Worksheet actions must never submit a form supplied by the embedding host. */
export function actionButton(doc: Document, text = "") {
  const button = doc.createElement("button");
  button.type = "button";
  button.textContent = text;
  return button;
}
