// Whether a new box asks anything of the pages that hold the old one.
//
// A key inside a line moves the model offsets of all later lines of its paragraph, and nothing
// else that pagination reads. Counting that as a changed profile would fill a page on every key.

import type { PersistentSequence } from '../../store/story-index/persistent-sequence.ts';
import { sequenceChanges } from '../../store/story-index/sequence-diff.ts';
import type {
  BlockProfile,
  BlockRules,
  CellProfile,
  ParagraphProfile,
  ProfileChange,
  RowProfile,
  SpacingFacts,
  TableProfile,
} from './block-box.ts';

const RANK = { same: 0, offsets: 1, different: 2 } as const;
const worse = (left: ProfileChange, right: ProfileChange): ProfileChange =>
  RANK[left] >= RANK[right] ? left : right;

export function profileChange(before: BlockProfile, after: BlockProfile): ProfileChange {
  if (before === after) return 'same';
  if (before.kind === 'paragraph')
    return after.kind === 'paragraph' ? paragraphChange(before, after) : 'different';
  return after.kind === 'table' ? tableChange(before, after) : 'different';
}

function paragraphChange(before: ParagraphProfile, after: ParagraphProfile): ProfileChange {
  const [a, b] = [before.lines, after.lines];
  if (
    !sameValues(a.heights, b.heights) ||
    !sameValues(a.hangs, b.hangs) ||
    !sameValues(a.topTrims, b.topTrims) ||
    !sameValues(a.flags, b.flags) ||
    !sameRules(before.rules, after.rules) ||
    !sameValues(before.anchors, after.anchors) ||
    before.notes.length !== after.notes.length ||
    before.notes.some(({ note, line }, at) => {
      const other = after.notes[at]!;
      return note !== other.note || line !== other.line;
    })
  )
    return 'different';
  return sameValues(a.offsets, b.offsets) ? 'same' : 'offsets';
}

function tableChange(before: TableProfile, after: TableProfile): ProfileChange {
  if (!sameRules(before.rules, after.rules) || !sameValues(before.grid, after.grid))
    return 'different';
  return entriesChange(before.rows, after.rows, rowChange);
}

function rowChange(before: RowProfile, after: RowProfile): ProfileChange {
  if (
    before.row !== after.row ||
    before.height !== after.height ||
    before.heightRule.rule !== after.heightRule.rule ||
    before.heightRule.value !== after.heightRule.value ||
    before.repeatsAsHeader !== after.repeatsAsHeader ||
    before.cantSplit !== after.cantSplit ||
    before.keepNext !== after.keepNext ||
    before.mergeBand !== after.mergeBand ||
    !sameValues(before.notes, after.notes) ||
    !sameValues(before.anchors, after.anchors) ||
    before.cells.length !== after.cells.length
  )
    return 'different';
  // The column widths of the cells act through the grid, which is compared for the table.
  return before.cells.reduce<ProfileChange>(
    (change, cell, at) => worse(change, cellChange(cell, after.cells[at]!)),
    'same'
  );
}

function cellChange(before: CellProfile, after: CellProfile): ProfileChange {
  if (before === after) return 'same';
  if (
    before.cell !== after.cell ||
    before.insetTop !== after.insetTop ||
    before.insetBottom !== after.insetBottom
  )
    return 'different';
  return entriesChange(before.blocks, after.blocks, (left, right) =>
    left.input.block === right.input.block
      ? profileChange(left.profile, right.profile)
      : 'different'
  );
}

/** Reads only the entries that two versions do not share. */
function entriesChange<Entry, Sums>(
  before: PersistentSequence<Entry, Sums>,
  after: PersistentSequence<Entry, Sums>,
  compare: (left: Entry, right: Entry) => ProfileChange
): ProfileChange {
  let change: ProfileChange = 'same';
  for (const { from, to, nextFrom, nextTo } of sequenceChanges(before, after)) {
    if (from !== nextFrom || to !== nextTo) return 'different';
    for (let at = from; at < to && change !== 'different'; at += 1)
      change = worse(change, compare(before.get(at)!, after.get(at)!));
  }
  return change;
}

function sameRules(before: BlockRules, after: BlockRules): boolean {
  return (
    before.spaceBefore === after.spaceBefore &&
    before.spaceAfter === after.spaceAfter &&
    sameSpacing(before.spacing, after.spacing) &&
    before.keepNext === after.keepNext &&
    before.keepLines === after.keepLines &&
    before.widowControl === after.widowControl &&
    before.breakBefore === after.breakBefore &&
    before.closesSection === after.closesSection &&
    before.groupKey === after.groupKey &&
    before.fillKey === after.fillKey &&
    before.borders.top === after.borders.top &&
    before.borders.between === after.borders.between &&
    before.borders.betweenGap === after.borders.betweenGap &&
    before.borders.bottom === after.borders.bottom
  );
}

function sameSpacing(before: SpacingFacts, after: SpacingFacts): boolean {
  return (
    before === after ||
    (before.contextual === after.contextual &&
      before.style === after.style &&
      before.opensWith === after.opensWith &&
      before.closesWith === after.closesWith &&
      before.removedAbove === after.removedAbove &&
      before.removedBelow === after.removedBelow &&
      before.list === after.list &&
      before.endsInList === after.endsInList &&
      before.inList.before === after.inList.before &&
      before.inList.after === after.inList.after &&
      before.automaticBefore === after.automaticBefore &&
      before.floats === after.floats)
  );
}

function sameValues(
  before: ArrayLike<number | string> | null,
  after: ArrayLike<number | string> | null
): boolean {
  if (before === after) return true;
  if (!before || !after || before.length !== after.length) return false;
  for (let at = 0; at < before.length; at += 1) if (before[at] !== after[at]) return false;
  return true;
}
