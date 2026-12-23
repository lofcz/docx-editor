// Reuse the rest of a sheet when a changed block occupies the same place.
// Store the new block in the page and in every checkpoint that can resume from it.
//
// Content below a block reads two things of it: its outline (box, spacing, borders, indents) and
// the flow state after it, which the checkpoints compare. It never reads the lines or the rows.
// So their content does not take part here: a tab, a link, a blank that hangs at a line end, or
// a line that now starts at another offset leaves the sheet below as it is.
import type { FlowCheckpoint, LayoutSession } from './layout-session.ts';
import type {
  BlockFragmentRecord,
  SemanticLayout,
  TableFragmentRecord,
} from './semantic-records.ts';
import { summarizeFlushedPage } from './field-page-furniture.ts';
import { flowCheckpointsMatch } from './flow-checkpoint.ts';
import { sameFragments } from './semantic-fragment-signature.ts';
import { isOutOfFlowTableFragment } from './table-float-position.ts';

/** A table that takes its height from the flow, and no more: text stands below it, not beside. */
const inFlow = (table: TableFragmentRecord): boolean =>
  !isOutOfFlowTableFragment(table) && !table.floatingWrap;

/** Whether the content below cannot tell the two fragments of one block apart. */
function sameOutline(old: BlockFragmentRecord, next: BlockFragmentRecord): boolean {
  if (old.kind === 'table')
    return (
      next.kind === 'table' &&
      inFlow(old) &&
      inFlow(next) &&
      old.id === next.id &&
      // The width of an autofit table follows its text, and nothing below it asks for it.
      old.box.y === next.box.y &&
      old.box.height === next.box.height
    );
  return (
    next.kind === 'paragraph' &&
    !old.outOfFlow &&
    !old.localPlaceholder &&
    !old.positionedFrame &&
    old.paragraphId === next.paragraphId &&
    sameFragments([old], [{ ...next, lines: old.lines, range: old.range }])
  );
}

/**
 * The page and checkpoints to keep when only the content of the block before `index` changed, or
 * null. `settled` is the first equal block of the tail plus its length: it is the block count
 * exactly when `index` opens that tail.
 */
export function reuseAfterText(
  session: Pick<LayoutSession, 'checkpoints' | 'keys'>,
  previous: SemanticLayout | null,
  blockCount: number,
  settled: number,
  index: number,
  current: FlowCheckpoint
) {
  if (settled !== blockCount || session.keys.length !== blockCount) return null;
  const prior = session.checkpoints;
  const old = prior[index]!;
  const page = previous?.pages[old.pageCount];
  if (
    !page ||
    old.pageCount !== current.pageCount ||
    old.lineCounter !== current.lineCounter ||
    old.pageFragments.length !== current.pageFragments.length ||
    page.hasBodyPageFields ||
    page.footnotes ||
    page.endnotes ||
    page.anchoredDrawings?.length ||
    !flowCheckpointsMatch(old, { ...current, pageFragments: old.pageFragments })
  )
    return null;
  let changed = -1;
  for (let i = 0; i < old.pageFragments.length; i++) {
    const before = old.pageFragments[i]!;
    const after = current.pageFragments[i]!;
    if (sameFragments([before], [after])) continue;
    if (changed >= 0 || !sameOutline(before, after) || page.fragments[i] !== before) return null;
    changed = i;
  }
  if (changed < 0) return null;
  const from = old.pageFragments[changed]!;
  const to = current.pageFragments[changed]!;
  // The kept page says that it holds no page field, so the new content may not bring one.
  if (summarizeFlushedPage([to], 0).hasBodyPageFields) return null;
  let end = index;
  while (end < prior.length && prior[end]!.pageCount === old.pageCount) {
    if (prior[end]!.pageFragments[changed] !== from) return null;
    end++;
  }
  return {
    page: {
      ...page,
      fragments: page.fragments.map((fragment) => (fragment === from ? to : fragment)),
    },
    updateCheckpoints(marks: FlowCheckpoint[]) {
      for (let at = index; at < end; at++) {
        const mark = marks[at]!;
        const fragments = mark.pageFragments.slice();
        fragments[changed] = to;
        marks[at] = { ...mark, pageFragments: fragments };
      }
    },
  };
}
