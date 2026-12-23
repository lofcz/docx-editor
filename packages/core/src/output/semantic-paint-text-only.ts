// Paint of a layout that differs from the painted one in the text of paragraphs that kept their
// lines in place. A plain key makes such a layout.
//
// The sheets, their blocks, headers and controls are the same objects then. Only the runs of the
// changed paragraphs are written, and a host keeps every element it borrowed.

import type { LayoutPages } from '../layout/flow/view/layout-pages.ts';
import { sheetPage } from '../layout/flow/view/page-place.ts';
import type { BlockFragmentRecord, PageRecord } from '../layout/semantic-records.ts';
import { planParagraphPatch, type RepaintParagraph } from './semantic-paint-paragraph-children.ts';
import { sameRecordExcept } from './semantic-paint-record-equality.ts';
import {
  finished,
  leaveSheetOut,
  retainedPage,
  retainPageTargets,
  retainedPaints,
  type RetainedPage,
} from './semantic-paint-retained.ts';
import { changedPageParts } from './semantic-paint-page-diff.ts';
import type { DrawnSheet } from './semantic-paint-sheets.ts';
import { planTableTextPatch } from './semantic-paint-table-retention.ts';

const NOTHING: ReadonlySet<string> = new Set();

/** The page with its changed paragraphs, and the writes that show them; null when it needs paint. */
function planPage(
  prior: RetainedPage,
  before: PageRecord,
  after: PageRecord,
  scale: number,
  writes: (() => void)[],
  changed: Set<string>,
  repaint: RepaintParagraph
): ReadonlyMap<BlockFragmentRecord, HTMLElement> | null {
  const parts = changedPageParts(before, after);
  if (
    !prior.blocks ||
    !parts ||
    parts.furniture ||
    parts.controls ||
    before.fragments.length !== after.fragments.length
  )
    return null;
  // In the order of the page: a later paint finds the place of a block by its neighbours.
  const blocks = new Map<BlockFragmentRecord, HTMLElement>();
  for (let index = 0; index < after.fragments.length; index += 1) {
    const [old, next] = [before.fragments[index]!, after.fragments[index]!];
    const root = prior.blocks.get(old);
    if (!root || old.id !== next.id) return null;
    blocks.set(next, root);
    if (old === next) continue;
    const write =
      old.kind === 'paragraph' && next.kind === 'paragraph'
        ? planParagraphPatch(root, old, next, scale, repaint)
        : old.kind === 'table' && next.kind === 'table'
          ? planTableTextPatch(root, old, next, scale, changed, repaint)
          : null;
    // Layout may place a block anew where nothing about it changed.
    if (!write && !sameRecordExcept(old, next, NOTHING)) return null;
    if (write) {
      writes.push(write);
      if (next.kind === 'paragraph') changed.add(next.paragraphId);
    }
  }
  return blocks;
}

/**
 * Writes the new text and answers the paragraphs it wrote to, or touches nothing and answers
 * null. The caller knows that nothing but the layout changed since the last paint.
 */
export function paintTextOnly(
  container: HTMLElement,
  layout: LayoutPages,
  drawn: readonly DrawnSheet[],
  scale: number,
  repaintOn: (page: DrawnSheet['view']) => RepaintParagraph
): ReadonlySet<string> | null {
  const retained = retainedPaints.get(container);
  if (
    !retained?.visible ||
    retained.layoutPages === layout ||
    !layout.sharesWith(retained.layoutPages) ||
    layout.count !== retained.layoutPages.count ||
    drawn.length !== retained.pages.length ||
    container.childElementCount !== drawn.length
  )
    return null;
  const writes: (() => void)[] = [];
  const changed = new Set<string>();
  const replaced = new Map<RetainedPage, RetainedPage>();
  for (let at = 0; at < drawn.length; at += 1) {
    const { view, materialized, waits, rests, grows } = drawn[at]!;
    const prior = retained.pages[at]!;
    if (prior.view.id !== view.id || prior.materialized !== materialized) return null;
    if ((waits || rests) && materialized) continue;
    // A sheet that is painted in part, or was until now, gets more blocks.
    if (grows !== undefined || (prior.materialized && !finished(prior))) return null;
    if (prior.view === view) continue;
    if (prior.view.index !== view.index || prior.view.top !== view.top) return null;
    if (!materialized || prior.view.record === view.record) {
      replaced.set(prior, retainPageTargets(prior, retainedPage(view, prior)));
      continue;
    }
    // What the sheet shows can be older than the last paint: it may have waited.
    const [before, after] = [prior.record, sheetPage(view)];
    if (prior.view.number.value !== view.number.value) return null;
    const blocks = planPage(prior, before, after, scale, writes, changed, repaintOn(view));
    if (!blocks) return null;
    replaced.set(prior, retainPageTargets(prior, retainedPage(view, { ...prior, blocks })));
  }
  for (const write of writes) write();
  drawn.forEach(({ leftOut }, at) => leaveSheetOut(retained.pages[at]!, leftOut));
  const now = (page: RetainedPage): RetainedPage => replaced.get(page) ?? page;
  const pages = retained.pages.map(now);
  retainedPaints.set(container, {
    ...retained,
    layoutPages: layout,
    pages,
    visible: retained.visible.map(now),
    byId: new Map(pages.map((page) => [page.view.id, page])),
    waiting: new Set(drawn.flatMap(({ waits, rests, view }) => (waits || rests ? view.index : []))),
  });
  return changed;
}
