// The boundary records of all content controls (`w:sdt`, CT_SdtBlock, CT_SdtRow, CT_SdtRun and
// CT_SdtCell, ECMA-376 Part 1, 17.5.2.29 to 17.5.2.32), moved on from layout to layout.
//
// A record depends on the control and on the pages that show its blocks. So a layout that follows
// another one makes the records again whose control changed or that stand on a changed page, and
// takes the others from the last placement.

import { spliced, type BlockRun } from './block-run.ts';
import type { ControlChange, ControlIndex } from './content-control-boundary-parts.ts';
import { sameRefs, type CollectedControl } from './content-control-collection.ts';
import { contentControlPropertiesOf } from './content-control-properties.ts';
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
  const end = Math.max(before.length, after.length);
  for (let at = 0; at < end; at += 1) {
    if (before[at] === after[at]) continue;
    const [old, now] = [before[at], after[at]];
    // A change outside every control often makes a page anew that holds nothing of one.
    if ((!old || holdsNothing(old)) && (!now || holdsNothing(now))) continue;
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

/** A record on a page, and the place of its control in the document order. */
interface Entry {
  readonly place: number;
  readonly record: ContentControlBoundaryRecord;
}

/** The part of a control on each of its pages. A control on one page shares its record with it. */
const partsOf = (record: ContentControlBoundaryRecord): readonly ContentControlBoundaryRecord[] =>
  record.fragments.length === 1 ? [record] : pageRecordsOf(record);

function recordsByPage(
  records: readonly ContentControlBoundaryRecord[],
  onPage: (() => void) | undefined
): RecordsByPage {
  const byPage: ContentControlBoundaryRecord[][] = [];
  for (const record of records)
    for (const part of partsOf(record)) {
      onPage?.();
      (byPage[part.fragments[0]!.pageIndex] ??= []).push(part);
    }
  return byPage;
}

/**
 * The lists of `last` with other ones for the pages `listed`. The controls at the places `open`
 * have new records. The others on those pages keep theirs.
 */
function relisted(
  { index: { holders }, contentControls: records }: Omit<ControlPlacement, 'byPage'>,
  count: number,
  last: RecordsByPage,
  listed: ReadonlySet<number>,
  open: readonly number[],
  onPage: (() => void) | undefined
): RecordsByPage {
  const byPage = last.slice(0, count);
  if (listed.size === 0) return byPage;
  const entries = new Map<number, Entry[]>();
  for (const at of listed) if (at < count) entries.set(at, []);
  const again = new Set<string>();
  for (const place of open) {
    const record = records[place]!;
    again.add(record.id);
    for (const part of partsOf(record))
      entries.get(part.fragments[0]!.pageIndex)?.push({ place, record: part });
  }
  for (const [at, own] of entries) {
    for (const record of last[at] ?? []) {
      const place = again.has(record.id) ? undefined : holders.places.of(record.id);
      if (place !== undefined) own.push({ place, record });
    }
    own.sort((left, right) => left.place - right.place);
    if (onPage) own.forEach(onPage);
    byPage[at] = own.map(({ record }) => record);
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
  if (!last) {
    const geometry = projector.geometryOf(pages);
    const records = index.controls.map((control) => projector.recordOf(control, geometry));
    return {
      index,
      pages,
      contentControls: records,
      byPage: recordsByPage(records, projector.onPage),
    };
  }
  const { controls, inBody, holders } = index;
  const changed = pageChange(index, last, pages);
  if (change === null && changed.pages.size === 0 && last.pages.length === pages.length)
    return last;

  const size = controls.length;
  const run: BlockRun = change?.run ?? { from: size, before: size, after: size };
  const inRun = (at: number): boolean => at >= run.from && at < run.after;
  const known = new Map<string, Known>();
  const remember = (at: number): void => {
    const control = last.index.controls[at]!;
    known.set(control.control.id, { control, record: last.contentControls[at]! });
  };
  for (let at = run.from; at < run.before; at += 1) remember(at);
  const places = new Set<number>();
  /** The controls of the run with the record that they had. */
  const stays = new Map<number, ContentControlBoundaryRecord>();
  for (let at = run.from; at < run.after; at += 1) {
    const control = controls[at]!;
    const old = known.get(control.control.id);
    if (old && !changed.controls.has(control.control.id) && sameControl(old.control, control))
      stays.set(at, old.record);
    else places.add(at);
  }
  if (changed.pages.size > 0) {
    for (const id of changed.controls) {
      const at = holders.places.of(id);
      if (at !== undefined) places.add(at);
    }
    // A header shows its controls on every page.
    for (let at = inBody; at < size; at += 1) places.add(at);
  }
  // A letter that moves no line leaves every control as it was.
  const { pages: before, contentControls, byPage: lists } = last;
  if (
    places.size === 0 &&
    before.length === pages.length &&
    run.before === run.after &&
    [...stays].every(([at, record]) => contentControls[at] === record)
  )
    return { index, pages, contentControls, byPage: lists };
  const open = [...places].sort((left, right) => left - right);
  for (const at of open) if (!inRun(at)) remember(at < run.from ? at : at + run.before - run.after);

  // The pages with another list than before.
  const listed = new Set<number>();
  const list = ({ fragments }: ContentControlBoundaryRecord): void => {
    for (const { pageIndex } of fragments) listed.add(pageIndex);
  };
  for (let at = run.from; at < run.before; at += 1) list(last.contentControls[at]!);
  // Every place of the run gets its record below, and some other places another one.
  const none = new Array<ContentControlBoundaryRecord>(run.after - run.from);
  const records = spliced(last.contentControls, run.from, run.before, none);
  for (const [at, record] of stays) records[at] = record;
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
      if (stays && !inRun(at)) continue;
      if (old) list(old);
      list(records[at]!);
    }
  }
  const placed = { index, pages, contentControls: records };
  const byPage = relisted(placed, pages.length, last.byPage, listed, open, projector.onPage);
  return { ...placed, byPage };
}

/** The record of both follows from the pages alone: nothing that it says of the control differs. */
function sameControl(left: CollectedControl, right: CollectedControl): boolean {
  return (
    left === right ||
    (left.nestingDepth === right.nestingDepth &&
      left.level === right.level &&
      left.paragraphId === right.paragraphId &&
      left.range?.start === right.range?.start &&
      left.range?.end === right.range?.end &&
      sameRefs(left.blockIds, right.blockIds) &&
      sameRefs(left.lockStack, right.lockStack) &&
      contentControlPropertiesOf(left.control) === contentControlPropertiesOf(right.control))
  );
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
