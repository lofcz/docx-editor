// Whether a new box asks anything of the pages that hold the old one.
//
// A key inside a line moves the model offsets of all later lines of its paragraph, and nothing
// else that pagination reads. Counting that as a changed profile would fill a page on every key.

import {
  LINE_FLAGS,
  type BlockProfile,
  type BlockRules,
  type ParagraphProfile,
  type ProfileChange,
  type SpacingFacts,
} from './block-box.ts';

/**
 * `mayCross`: the paragraph ends a section or stands before a page break of the file, where an
 * empty one may cross the bottom of its page. Elsewhere a page places the first letter of an empty
 * paragraph where its mark stood.
 */
export function profileChange(
  before: BlockProfile,
  after: BlockProfile,
  mayCross = true
): ProfileChange {
  if (before === after) return 'same';
  if (before.kind === 'paragraph')
    return after.kind === 'paragraph' ? paragraphChange(before, after, mayCross) : 'different';
  // Where a page cuts a row depends on every line of its cells, which no profile holds.
  return 'different';
}

/** The flags of lines without a break: nothing, or that the line is empty. */
const breaksNowhere = (flags: readonly number[]): boolean =>
  flags.every((flag) => flag === 0 || flag === LINE_FLAGS.empty);

function paragraphChange(
  before: ParagraphProfile,
  after: ParagraphProfile,
  mayCross: boolean
): ProfileChange {
  const [a, b] = [before.lines, after.lines];
  const isTextOnly = !mayCross && breaksNowhere(a.flags) && breaksNowhere(b.flags);
  if (
    !sameValues(a.heights, b.heights) ||
    !sameValues(a.hangs, b.hangs) ||
    !sameValues(a.topTrims, b.topTrims) ||
    (!isTextOnly && !sameValues(a.flags, b.flags)) ||
    !sameRules(before.rules, after.rules) ||
    (!isTextOnly && !sameEmptyMark(before.rules, after.rules)) ||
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
    before.frame?.token === after.frame?.token &&
    before.frame?.isDropCap === after.frame?.isDropCap &&
    before.groupKey === after.groupKey &&
    before.fillKey === after.fillKey &&
    before.borders.top === after.borders.top &&
    before.borders.between === after.borders.between &&
    before.borders.betweenGap === after.borders.betweenGap &&
    before.borders.bottom === after.borders.bottom
  );
}

const sameEmptyMark = (before: BlockRules, after: BlockRules): boolean =>
  before.emptyMark?.paints === after.emptyMark?.paints &&
  before.emptyMark?.hidden === after.emptyMark?.hidden;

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
