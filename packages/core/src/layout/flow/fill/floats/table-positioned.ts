// A positioned table that stays in the text run, because it has to break over pages
// (`table-text-float-break.ts`, `table-pinned-break.ts`).

import type { TableContent } from '../../../boxes/table-boxes.ts';
import type { TableFrames } from '../../../boxes/table-run.ts';
import type { TableFragmentRecord } from '../../../semantic-records.ts';
import type { TableFlowDeps } from '../../../table-flow-deps.ts';
import type { PinnedBreakDeps } from '../../../table-pinned-break.ts';

/** What the page gives it. */
export interface PositionedRun extends TableFrames {
  readonly rules: Pick<TableFlowDeps, 'floatRefusesOverlap'> & PinnedBreakDeps;
  /** What its last part says of the text beside it. Null for a table that stands in line. */
  readonly wrap: NonNullable<TableFragmentRecord['floatingWrap']> | null;
  /** The table above it in a stack ends here, and both measure from the page. */
  readonly stackTop?: number | undefined;
}

const inRun = new WeakMap<TableContent, { content: TableContent; at: { place: PositionedRun } }>();

/** The table with the rules of its page. One object for each table, so that it can go on. */
export function contentInRun(own: TableContent, place: PositionedRun): TableContent {
  let known = inRun.get(own);
  if (!known) {
    const at = { place };
    const rules: PositionedRun['rules'] = {
      floatRefusesOverlap: (table) => at.place.rules.floatRefusesOverlap?.(table) ?? false,
      pinnedBreakAllowed: (table) => at.place.rules.pinnedBreakAllowed?.(table) ?? true,
    };
    known = { content: { ...own, deps: { ...own.deps, ...rules } }, at };
    inRun.set(own, known);
  }
  known.at.place = place;
  return known.content;
}
