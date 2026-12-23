import { lateLinesOf } from './late-lines.ts';
import type { LayoutBox, ParagraphFragmentRecord } from './semantic-records.ts';

/** Include hanging markers and tabbed text outside the paragraph's wrapping column. */
export function paragraphContentBounds(fragment: ParagraphFragmentRecord): LayoutBox {
  const { box, marker } = fragment;
  if (fragment.clipToBox) return box;
  const end = box.x + box.width;
  let left = box.x;
  let right = end;
  if (marker) {
    left = Math.min(left, marker.box.x);
    right = Math.max(right, marker.box.x + marker.box.width);
  }
  const reach = lateLinesOf(fragment)?.source.reach();
  if (reach) {
    left = Math.min(left, reach.left);
    right = Math.max(right, reach.right);
  }
  for (const line of reach ? [] : fragment.lines) {
    for (const { box: span } of line.spans) {
      if (span.x < left) left = span.x;
      if (span.x + span.width > right) right = span.x + span.width;
    }
    for (const drawing of line.drawings ?? []) {
      left = Math.min(left, drawing.x);
      right = Math.max(right, drawing.x + drawing.width);
    }
  }
  return left === box.x && right === end ? box : { ...box, x: left, width: right - left };
}
