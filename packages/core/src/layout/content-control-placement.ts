// The boundary records of all content controls (`w:sdt`, CT_SdtBlock, CT_SdtRow, CT_SdtRun and
// CT_SdtCell, ECMA-376 Part 1, 17.5.2.29 to 17.5.2.32), moved on from layout to layout.
//
// A record depends on the control and on the pages that show its blocks. So a layout that follows
// another one makes the records again whose control changed or that stand on a changed page, and
// takes the others from the last placement.

import type { BlockRun } from './block-run.ts';
import type { ControlChange, ControlIndex } from './content-control-boundary-parts.ts';
import type { CollectedControl } from './content-control-collection.ts';
import type { ContentControlBoundaryRecord } from './semantic-records.ts';

/** What one page holds of the blocks that controls stand on. */
interface PageShare {
  readonly blocks: readonly { readonly blockId: string }[];
  readonly spans: readonly { readonly paragraphId: string }[];
}

/** The records with a part on each page. A page without any can have no list. */
type RecordsByPage = readonly (readonly ContentControlBoundaryRecord[] | undefined)[];

export interface ControlPlacement<Page extends PageShare = PageShare> {
  readonly index: ControlIndex;
  readonly pages: readonly Page[];
  readonly contentControls: readonly ContentControlBoundaryRecord[];
  readonly byPage: RecordsByPage;
}

/** How a record is made, and when two are the same. */
export interface ControlProjector<Page extends PageShare, Geometry> {
  /** The blocks on some pages, in page order. */
  geometryOf(pages: readonly Page[]): Geometry;
  recordOf(control: CollectedControl, geometry: Geometry): ContentControlBoundaryRecord;
  same(left: ContentControlBoundaryRecord, right: ContentControlBoundaryRecord): boolean;
  /** Counts the entries of the page lists. */
  onPage?(): void;
}

const holdsNothing = ({ blocks, spans }: PageShare): boolean =>
  blocks.length === 0 && spans.length === 0;

/** The pages that hold other blocks than before, and the controls that a change of them reaches. */
interface PageChange {
  readonly pages: ReadonlySet<number>;
  readonly controls: ReadonlySet<string>;
}

function pageChange(
  { holders }: ControlIndex,
  last: ControlPlacement | undefined,
  after: readonly PageShare[]
): PageChange {
  const before = last?.pages ?? [];
  const pages = new Set<number>();
  const controls = new Set<string>();
  const ids = new Set<string>();
  for (let at = 0; at < Math.max(before.length, after.length); at += 1) {
    const [old, now] = [before[at], after[at]];
    // A change outside every control often makes a page anew that holds nothing of one.
    if (old === now || ((!old || holdsNothing(old)) && (!now || holdsNothing(now)))) continue;
    pages.add(at);
    for (const { id } of last?.byPage[at] ?? []) controls.add(id);
    for (const { blockId } of now?.blocks ?? []) ids.add(blockId);
    for (const { paragraphId } of now?.spans ?? []) ids.add(paragraphId);
  }
  const lists = new Set<readonly CollectedControl[]>();
  for (const id of ids)
    for (const held of [holders.blocks.get(id), holders.paragraphs.get(id)])
      if (held) lists.add(held);
  for (const list of lists)
    for (const { control, paragraphId, blockIds } of list) {
      if (controls.has(control.id)) continue;
      let stands = paragraphId !== undefined && ids.has(paragraphId);
      for (let at = 0; !stands && at < blockIds.length; at += 1) stands = ids.has(blockIds[at]!);
      if (stands) controls.add(control.id);
    }
  return { pages, controls };
}

/** Records of a control on several pages, each with the fragment of its page. */
const perPage = new WeakMap<
  ContentControlBoundaryRecord,
  readonly ContentControlBoundaryRecord[]
>();
function pageRecordsOf(
  record: ContentControlBoundaryRecord
): readonly ContentControlBoundaryRecord[] {
  let own = perPage.get(record);
  if (!own) {
    own = record.fragments.map((fragment, firstFragmentIndex) => ({
      ...record,
      firstFragmentIndex,
      fragments: [fragment],
    }));
    perPage.set(record, own);
  }
  return own;
}

/** The lists of `pages`, or of every page when they are not named. The others are those of `last`. */
function recordsByPage(
  records: readonly ContentControlBoundaryRecord[],
  count: number,
  last: RecordsByPage,
  pages: ReadonlySet<number> | null,
  onPage: (() => void) | undefined
): RecordsByPage {
  const byPage: (ContentControlBoundaryRecord[] | undefined)[] = [];
  const kept = byPage as (readonly ContentControlBoundaryRecord[] | undefined)[];
  for (let at = 0; at < count; at += 1)
    kept.push(pages === null || pages.has(at) ? undefined : last[at]);
  if (pages?.size === 0) return byPage;
  for (const record of records) {
    const { fragments } = record;
    for (let at = 0; at < fragments.length; at += 1) {
      const { pageIndex } = fragments[at]!;
      if (pages !== null && !pages.has(pageIndex)) continue;
      onPage?.();
      // A control on one page shares its record with that page.
      const own = fragments.length === 1 ? record : pageRecordsOf(record)[at]!;
      const list = byPage[pageIndex];
      if (list) list.push(own);
      else byPage[pageIndex] = [own];
    }
  }
  return byPage;
}

/**
 * The placement of the controls on `pages`. `change` is the difference between the index of
 * `last` and `index`, or null when they are the same.
 */
export function placeControls<Page extends PageShare, Geometry>(
  index: ControlIndex,
  pages: readonly Page[],
  last: ControlPlacement<Page> | undefined,
  change: ControlChange | null,
  projector: ControlProjector<Page, Geometry>
): ControlPlacement<Page> {
  const { controls, inBody } = index;
  const changed = pageChange(index, last, pages);
  if (last && change === null && changed.pages.size === 0 && last.pages.length === pages.length)
    return last;

  const size = controls.length;
  const none: BlockRun = { from: size, before: size, after: size };
  const run = !last ? { from: 0, before: 0, after: size } : (change?.run ?? none);
  const moved = run.before - run.after;
  const known = new Map<string, Known>();
  const remember = (at: number): void => {
    const control = last!.index.controls[at]!;
    known.set(control.control.id, { control, record: last!.contentControls[at]! });
  };
  for (let at = run.from; at < run.before; at += 1) remember(at);
  const records = new Array<ContentControlBoundaryRecord>(size);
  const open: number[] = [];
  for (let at = 0; at < size; at += 1) {
    if (at >= run.from && at < run.after) open.push(at);
    else {
      const before = at < run.from ? at : at + moved;
      // A header shows its controls on every page.
      const stays =
        changed.pages.size === 0 ||
        (at < inBody && !changed.controls.has(controls[at]!.control.id));
      if (stays) records[at] = last!.contentControls[before]!;
      else {
        open.push(at);
        remember(before);
      }
    }
  }

  // The pages with another list than before.
  const listed = last ? new Set<number>() : null;
  const list = ({ fragments }: ContentControlBoundaryRecord): void => {
    for (const { pageIndex } of fragments) listed?.add(pageIndex);
  };
  for (let at = run.from; at < run.before; at += 1) list(last!.contentControls[at]!);
  if (open.length > 0) {
    const near = new Set(changed.pages);
    const isNear = (at: number): boolean =>
      at < inBody &&
      addPages(near, controls[at]!, known.get(controls[at]!.control.id), pages, change);
    let read = pages;
    if (open.every(isNear)) {
      const some: Page[] = [];
      for (const at of [...near].sort((left, right) => left - right))
        if (at < pages.length) some.push(pages[at]!);
      read = some;
    }
    const geometry = projector.geometryOf(read);
    for (const at of open) {
      const record = projector.recordOf(controls[at]!, geometry);
      const old = known.get(controls[at]!.control.id)?.record;
      const stays = old !== undefined && projector.same(old, record);
      records[at] = stays ? old : record;
      if (stays && !(at >= run.from && at < run.after)) continue;
      if (old) list(old);
      list(records[at]!);
    }
  }

  const byPage = recordsByPage(records, pages.length, last?.byPage ?? [], listed, projector.onPage);
  return { index, pages, contentControls: records, byPage };
}

/** A control of the last placement and its record there. */
interface Known {
  readonly control: CollectedControl;
  readonly record: ContentControlBoundaryRecord;
}

/**
 * Add to `near`, which has the changed pages, the others that `control` can stand on. False when
 * they are not known: for a new control, and for one that took over a block from another.
 */
function addPages(
  near: Set<number>,
  control: CollectedControl,
  known: Known | undefined,
  pages: readonly PageShare[],
  change: ControlChange | null
): boolean {
  if (!known) return false;
  const { control: before, record } = known;
  for (const { pageIndex } of record.fragments) near.add(pageIndex);
  if (control === before) return true;
  const { paragraphId } = control;
  if (paragraphId !== before.paragraphId) return false;
  if (paragraphId === undefined) {
    const own = new Set(before.blockIds);
    return control.blockIds.every((id) => own.has(id) || change?.come.has(id) === true);
  }
  // Another range of the same paragraph can reach a page that did not change. The pages of a
  // paragraph follow each other.
  const holds = (at: number): boolean =>
    pages[at]?.spans.some((span) => span.paragraphId === paragraphId) === true;
  const start = [...near].filter(holds);
  for (const at of start) {
    for (let next = at - 1; !near.has(next) && holds(next); next -= 1) near.add(next);
    for (let next = at + 1; !near.has(next) && holds(next); next += 1) near.add(next);
  }
  return start.length > 0;
}
