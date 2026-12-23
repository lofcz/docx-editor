// Blocks of a note story moved up or down, and where they end.

import type { BlockFragmentRecord, ParagraphFragmentRecord } from './semantic-records.ts';
import { isOutOfFlowFragment } from './fragment-flow.ts';
import { movedListMarker } from './list-marker-move.ts';

/** Translate one paragraph fragment (and every box inside it) by `dy`. */
export function shiftParagraphFragment(
  fragment: ParagraphFragmentRecord,
  dy: number
): ParagraphFragmentRecord {
  if (dy === 0) return fragment;
  return {
    ...fragment,
    box: { ...fragment.box, y: fragment.box.y + dy },
    ...(fragment.shadingBox
      ? { shadingBox: { ...fragment.shadingBox, y: fragment.shadingBox.y + dy } }
      : {}),
    ...(fragment.bottomBorder
      ? {
          bottomBorder: {
            ...fragment.bottomBorder,
            box: { ...fragment.bottomBorder.box, y: fragment.bottomBorder.box.y + dy },
          },
        }
      : {}),
    ...(fragment.borders
      ? {
          borders: fragment.borders.map((stroke) => ({
            ...stroke,
            box: { ...stroke.box, y: stroke.box.y + dy },
          })),
        }
      : {}),
    ...(fragment.marker
      ? { marker: movedListMarker(fragment.marker, (box) => ({ ...box, y: box.y + dy })) }
      : {}),
    lines: fragment.lines.map((line) => ({
      ...line,
      box: { ...line.box, y: line.box.y + dy },
      spans: line.spans.map((span) => ({
        ...span,
        box: { ...span.box, y: span.box.y + dy },
      })),
    })),
  };
}

/** Translate a block list by `dy` (paragraphs deep, other blocks by their outer box). */
export function shiftFragments(
  fragments: readonly BlockFragmentRecord[],
  dy: number
): BlockFragmentRecord[] {
  if (dy === 0) return [...fragments];
  return fragments.map((fragment) => {
    if (fragment.kind === 'paragraph') return shiftParagraphFragment(fragment, dy);
    return {
      ...fragment,
      box: { ...fragment.box, y: fragment.box.y + dy },
    };
  });
}

/** Bottom-most fragment edge of a story-relative block list. */
export function fragmentFlowBottom(fragments: readonly BlockFragmentRecord[]): number {
  let bottom = 0;
  for (const fragment of fragments) {
    if (isOutOfFlowFragment(fragment)) continue;
    bottom = Math.max(bottom, fragment.box.y + fragment.box.height);
  }
  return bottom;
}
