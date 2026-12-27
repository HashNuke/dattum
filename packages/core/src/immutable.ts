// Use the native shallow freeze. Nested values must already be owned.
// Missing worksheet layers share this immutable baseline when recording
// history, so an absent layer never allocates a new array during an edit.
export const freeze = Object.freeze;
export const empty: readonly never[] = freeze([]);
