// The record of a paragraph that stands at another height than before.
//
// Below an edit most blocks only move. Their lines, spans and markers are the same, and every
// top in the record is the top of its line. So the record is the earlier one with new tops, added
// up as `paragraphFragment` adds them up: a moved record equals one that is made anew.

import type { BlockFragmentRecord, LineRecord } from '../../semantic-records.ts';
import { lateLinesOf, lineCountOf, withLateLines, type FragmentFrame } from '../../late-lines.ts';
import type { PlacedBox } from '../page-filler.ts';
import { hasSingleOwner, rememberSingleOwner } from '../../story-fragments.ts';

const atTop = (line: LineRecord, y: number): LineRecord => ({
  ...line,
  spans: line.spans.map((span) => ({ ...span, box: { ...span.box, y } })),
  box: { ...line.box, y },
});

/**
 * `fragment` for the same lines at `placed`, in a column whose left edge is `columnLeft`. Null
 * where the record reads more of its page than its height: at the page top, beside floats, in
 * another column, and with pictures, rules or a fill, which the page can cut.
 */
export function movedParagraph(
  fragment: BlockFragmentRecord,
  placed: PlacedBox,
  columnLeft: number
): BlockFragmentRecord | null {
  if (
    fragment.kind !== 'paragraph' ||
    placed.beside ||
    placed.outOfFlow ||
    placed.keptBelow !== undefined ||
    placed.ruleRoom !== 0 ||
    fragment.borders ||
    fragment.bottomBorder ||
    fragment.shadingBox ||
    fragment.positionedFrame ||
    fragment.localPlaceholder ||
    fragment.marker?.picture ||
    fragment.box.x !== columnLeft + fragment.indent.left ||
    lineCountOf(fragment) === 0
  )
    return null;
  const { marker, spacing } = fragment;
  const late = lateLinesOf(fragment);
  // The lines are at hand where they hold a picture, which the page can cut.
  if (!late && fragment.lines.some(({ drawings }) => drawings)) return null;
  const top = placed.y + placed.spaceBefore + placed.ruleRoom;
  const lines: LineRecord[] = [];
  let y = top;
  if (late) y = late.source.bottomFrom(top);
  else
    for (const line of fragment.lines) {
      lines.push(atTop(line, y));
      y += line.box.height;
    }
  const frame: FragmentFrame = {
    ...(late?.frame ?? fragment),
    ...(marker
      ? {
          marker: {
            ...marker,
            box: { ...marker.box, y: top },
            ...(marker.pieces
              ? {
                  pieces: marker.pieces.map((piece) => ({
                    ...piece,
                    box: { ...piece.box, y: top },
                  })),
                }
              : {}),
          },
        }
      : {}),
    box: { ...fragment.box, y: placed.y, height: Math.max(y + spacing.after - placed.y, 0) },
  };
  const moved = late ? withLateLines(frame, late.source, top) : { ...frame, lines };
  if (hasSingleOwner(fragment)) rememberSingleOwner(moved);
  return moved;
}
