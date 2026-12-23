// The lines that a part of a paragraph shows: those of its box, or those of the page where a float
// narrows them.

import type { ParagraphProfile } from '../../boxes/block-box.ts';
import type { PendingLine } from '../../pending-line.ts';
import { lineAt, lineCount, lineFrom } from '../fill/line-runs.ts';
import type { PlacedBox } from '../page-filler.ts';

export interface PartLines {
  /** Lines of the paragraph, and the part `[from, to)` of them. */
  readonly lines: readonly PendingLine[];
  readonly from: number;
  readonly to: number;
  readonly skips?: ArrayLike<number>;
}

/** `clear` gives the lines of the box, which stand clear of all floats. */
export function partLines(
  { from, to, beside }: PlacedBox,
  { lines: profile }: ParagraphProfile,
  clear: () => readonly PendingLine[]
): PartLines {
  if (!beside)
    return {
      lines: clear(),
      from: lineAt(profile, from),
      to: to ? lineAt(profile, to) : lineCount(profile),
    };
  const { broken, skips } = beside;
  const end = to ? broken.findIndex(({ start }) => start === to.offset) : broken.length;
  if (from.offset === (profile.offsets[0] ?? 0))
    return { lines: broken, from: 0, to: end, ...(skips ? { skips } : {}) };
  // A part that goes on has lines above it on an earlier page, so its first line is not line 0.
  const above = Math.max(1, lineFrom(profile, from.offset).line);
  const shifted =
    skips && Float64Array.from({ length: above + skips.length }, (_, at) => skips[at - above] ?? 0);
  return {
    lines: [...clear().slice(0, above), ...broken],
    from: above,
    to: above + end,
    ...(shifted ? { skips: shifted } : {}),
  };
}
