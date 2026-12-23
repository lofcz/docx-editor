// The pages with new text in one table cell, when the row keeps its height.
//
// Part of the bridge of `kept-pages.ts`, for the same reason and as long. The row of the cell is
// placed again where it stands, by the update that a pass uses (`table-text-update.ts`); the
// table, its other rows and every page that does not show the row stay.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { bodyLineId } from './body-line-id.ts';
import { carryPageOrder } from './document-order.ts';
import type { SectionPrepass } from './section-prepass-types.ts';
import type {
  PageRecord,
  ParagraphFragmentRecord,
  TableFragmentRecord,
} from './semantic-records.ts';
import {
  createTableBorderOwnershipBudget,
  createTableVMergeResolveBudget,
  type TableFlowDeps,
} from './semantic-table-layout.ts';
import { carryPageParagraphNames } from './story-fragments.ts';
import { carryTableAutofitScope } from './table-autofit-context.ts';
import { carryPageTableContributions } from './table-caret-context.ts';
import { carryTableTextUpdate } from './table-page-restart.ts';
import { updateTableText } from './table-text-update.ts';
import { registerTableWidthReuseScope } from './table-width-reuse-scope.ts';

/**
 * What a table row takes from its pass, without the pass: no flow position, no floats, and no
 * sink for drawings. A page or a cell that needs one of those is not updated here.
 */
export function stillTableDeps({
  onCellBreakKey: _keys,
  pageOccurrenceKey: _occurrence,
  tableProbeFrame: _frame,
  hostedStory: _hosted,
  anchorFrameBase: _base,
  pageContentClip: _clip,
  publishAnchoredDrawings: _publish,
  collectAnchoredDrawings: _collect,
  columnBoxForParagraph: _column,
  onAnchorShift: _shift,
  onAnchorRepublish: _republish,
  pageExclusionZones: _zones,
  paragraphOrderIndex: _order,
  ...values
}: TableFlowDeps): TableFlowDeps {
  return { ...values, nextLineId: bodyLineId };
}

/** The fragments of a paragraph in the tables of a page. */
export function cellFragments(page: PageRecord, paragraphId: string): ParagraphFragmentRecord[] {
  const found: ParagraphFragmentRecord[] = [];
  const visit = (table: TableFragmentRecord): void => {
    for (const { cells } of table.rows)
      for (const { blocks } of cells)
        for (const block of blocks)
          if (block.kind === 'table') visit(block);
          else if (block.paragraphId === paragraphId) found.push(block);
  };
  for (const fragment of page.fragments) if (fragment.kind === 'table') visit(fragment);
  return found;
}

/** The top-level table of a page that shows the paragraph in one of its cells. */
export function tableAround(page: PageRecord, paragraphId: string): TableFragmentRecord | null {
  const shows = (table: TableFragmentRecord): boolean =>
    table.rows.some(({ cells }) =>
      cells.some(({ blocks }) =>
        blocks.some((block) =>
          block.kind === 'table' ? shows(block) : block.paragraphId === paragraphId
        )
      )
    );
  for (const fragment of page.fragments)
    if (fragment.kind === 'table' && shows(fragment)) return fragment;
  return null;
}

/**
 * The pages `[from, to]` after `before` became `after` in one cell, or null when a pass has to
 * decide.
 */
export function pagesWithCellText(
  before: OoxmlElement,
  after: OoxmlElement,
  pages: readonly PageRecord[],
  { from, to }: { readonly from: number; readonly to: number },
  prepass: SectionPrepass,
  still: TableFlowDeps
): ReadonlyMap<number, PageRecord> | null {
  const deps: TableFlowDeps = {
    ...still,
    borderOwnershipBudget: createTableBorderOwnershipBudget(),
    vMergeResolveBudget: createTableVMergeResolveBudget(),
  };
  registerTableWidthReuseScope(deps, carryTableAutofitScope(prepass, prepass, true, deps));
  // The update asks what stands on the page before and after the row.
  const first = Math.max(0, from - 1);
  const near = pages.slice(first, to + 2);
  const update = updateTableText(before, after, near, prepass.contentWidth, deps);
  if (!update || update.lineDelta !== 0) return null;
  carryTableTextUpdate(near, after.id, update.replacements, update.textStructure, 0);
  const changed = new Map<number, PageRecord>();
  for (const [at, page] of update.pages.entries()) {
    const old = near[at]!;
    if (page === old) continue;
    // One row in its place: the page names the same paragraphs, in the same cells and order.
    carryPageParagraphNames(old, page);
    carryPageTableContributions(old, page);
    carryPageOrder(old, page);
    changed.set(first + at, page);
  }
  return changed;
}
