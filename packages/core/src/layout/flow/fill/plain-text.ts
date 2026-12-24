// Paragraphs that no page rule asks about.
//
// Most blocks of a page only stand there: they have no border, frame, break, note, float or keep
// rule. When such a paragraph fits as a whole below other text, its place follows from its spacing
// and its line heights. This says once for a block whether it is one, so a page that is filled
// again, because the text above it moved, adds its heights up and asks nothing else.

import { LINE_FLAGS } from '../../boxes/block-box.ts';
import type { FlowPlace } from '../flow-token.ts';
import type { FlowBlock } from '../page-filler.ts';

export interface PlainText {
  readonly from: FlowPlace;
  readonly heights: readonly number[];
  /** The spacing below the last line, which may cross the bottom margin. */
  readonly hang: number;
}

const ENDS_COLUMN = LINE_FLAGS.pageBreakAfter | LINE_FLAGS.columnBreakAfter;
const known = new WeakMap<FlowBlock, PlainText | null>();

/** The lines of a paragraph without any rule for its page, or null for every other block. */
export function plainTextOf(block: FlowBlock): PlainText | null {
  let plain = known.get(block);
  if (plain === undefined) known.set(block, (plain = read(block)));
  return plain;
}

function read(block: FlowBlock): PlainText | null {
  const { profile } = block.box;
  if (profile.kind !== 'paragraph' || block.room || block.opensSection) return null;
  const { lines, rules, notes, anchors } = profile;
  const { borders } = rules;
  if (
    rules.keepNext ||
    rules.breakBefore ||
    rules.frame ||
    rules.closesSection ||
    rules.groupKey !== '' ||
    borders.top + borders.between + borders.bottom > 0 ||
    notes.length > 0 ||
    anchors.length > 0
  )
    return null;
  const { heights, flags, hangs, offsets } = lines;
  if (heights.length === 0) return null;
  for (let line = 0; line < heights.length; line += 1) if (flags[line]! & ENDS_COLUMN) return null;
  return {
    from: { block: block.id, offset: offsets[0] ?? 0 },
    heights,
    hang: hangs?.[heights.length - 1] ?? 0,
  };
}
