// What a layout shares with the one before it when only the lines of a paragraph changed.
//
// A text that leaves every line in its place moves no box: pages, tables, controls and the other
// paragraphs stand where they stood. A reader of places or of anything but that text keeps its
// answer while the frame is the same.

import type { SemanticLayout } from './semantic-records.ts';

const frames = new WeakMap<SemanticLayout, object>();

/** The same object for layouts that differ in the lines of paragraphs alone. */
export function layoutFrame(layout: SemanticLayout): object {
  let frame = frames.get(layout);
  if (!frame) frames.set(layout, (frame = {}));
  return frame;
}

/** `next` is `previous` with other lines in the same places. */
export function keepLayoutFrame(previous: SemanticLayout, next: SemanticLayout): void {
  frames.set(next, layoutFrame(previous));
}
