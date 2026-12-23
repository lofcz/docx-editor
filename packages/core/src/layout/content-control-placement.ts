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

type RecordsByPage = ReadonlyMap<number, readonly ContentControlBoundaryRecord[]>;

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

/** The pages that hold other blocks than before, and the blocks they hold or held. */
interface PageChange {
  readonly pages: ReadonlySet<number>;
  readonly ids: ReadonlySet<string>;
}

function pageChange(before: readonly PageShare[], after: readonly PageShare[]): PageChange {
  const pages = new Set<number>();
  const ids = new Set<string>();
  for (let at = 0; at < Math.max(before.length, after.length); at += 1) {
    const [old, now] = [before[at], after[at]];
    // A change outside every control often makes a page anew that holds nothing of one.
    if (old === now || ((!old || holdsNothing(old)) && (!now || holdsNothing(now)))) continue;
    pages.add(at);
    for (const share of [old, now]) {
      for (const { blockId } of share?.blocks ?? []) ids.add(blockId);
      for (const { paragraphId } of share?.spans ?? []) ids.add(paragraphId);
    }
  }
  return { pages, ids };
}

const standsOn = ({ paragraphId, blockIds }: CollectedControl, ids: ReadonlySet<string>): boolean =>
  (paragraphId !== undefined && ids.has(paragraphId)) || blockIds.some((id) => ids.has(id));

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

function recordsByPage(
  records: readonly ContentControlBoundaryRecord[],
  onPage: (() => void) | undefined
): RecordsByPage {
  const byPage = new Map<number, ContentControlBoundaryRecord[]>();
  for (const record of records) {
    const { fragments } = record;
    // A control on one page shares its record with that page.
    const own = fragments.length === 1 ? [record] : pageRecordsOf(record);
    for (const [at, { pageIndex }] of fragments.entries()) {
      onPage?.();
      const list = byPage.get(pageIndex);
      if (list) list.push(own[at]!);
      else byPage.set(pageIndex, [own[at]!]);
    }
  }
  return byPage;
}

/** The control of `last` at a place of the later index, when it lies outside the changed run. */
const placeBefore = (at: number, { from, before, after }: BlockRun): number =>
  at < from ? at : at >= after ? at - after + before : -1;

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
  const changed = pageChange(last?.pages ?? [], pages);
  if (last && change === null && changed.pages.size === 0 && last.pages.length === pages.length)
    return last;

  const size = controls.length;
  const none: BlockRun = { from: size, before: size, after: size };
  const run = !last ? { from: 0, before: 0, after: size } : (change?.run ?? none);
  const records = new Array<ContentControlBoundaryRecord>(size);
  const open: number[] = [];
  for (let at = 0; at < size; at += 1) {
    const before = placeBefore(at, run);
    // A header shows its controls on every page.
    const stays =
      last !== undefined &&
      before >= 0 &&
      (changed.pages.size === 0 || (at < inBody && !standsOn(controls[at]!, changed.ids)));
    if (stays) records[at] = last.contentControls[before]!;
    else open.push(at);
  }

  if (open.length > 0) {
    const known = new Map<string, Known>();
    if (last) {
      const remember = (at: number): void => {
        const control = last.index.controls[at]!;
        known.set(control.control.id, { control, record: last.contentControls[at]! });
      };
      for (let at = run.from; at < run.before; at += 1) remember(at);
      for (const at of open) {
        const before = placeBefore(at, run);
        if (before >= 0) remember(before);
      }
    }
    const near = new Set(changed.pages);
    const isNear = (at: number): boolean =>
      at < inBody &&
      addPages(near, controls[at]!, known.get(controls[at]!.control.id), pages, change);
    const geometry = projector.geometryOf(
      open.every(isNear) ? pages.filter((_, at) => near.has(at)) : pages
    );
    for (const at of open) {
      const record = projector.recordOf(controls[at]!, geometry);
      const old = known.get(controls[at]!.control.id)?.record;
      records[at] = old && projector.same(old, record) ? old : record;
    }
  }

  const byPage = recordsByPage(records, projector.onPage);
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
    return control.blockIds.every((id) => own.has(id) || change?.ids.has(id) === true);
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
