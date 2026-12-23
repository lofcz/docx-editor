// Keeps the pages of one story valid, one page at a time.
//
// A page is valid when it starts where the page before it ends, has the environment of its
// place, and read nothing that changed since. An edit marks the pages that read the changed
// blocks. A step fills one marked page and compares its end with the start of the next page:
// equal, and the pages after it stand as they are; different, and the next page is marked.
// The work can stop after any step and go on anywhere, so the visible pages can come first.
//
// The result does not depend on the order of the steps or on what the pages held before. Each
// page is computed only from its token, the blocks and its environment. Repeating the steps
// until nothing is marked gives the pages of a fresh layout.

import { PersistentSequence, type Measure } from '../../store/story-index/persistent-sequence.ts';
import { endsFlow, sameFlowToken, type FlowToken } from './flow-token.ts';
import {
  countsAfter,
  PAGE_SUMS,
  readsWrongParity,
  unsettledIn,
  type FlowEntry,
  type GapEntry,
  type PageCounts,
  type PageEntry,
  type PageFill,
  type PageSums,
} from './page-entry.ts';

/** One version of a story as the flow reads it. A new version is a new source. */
export interface FlowSource<Content> {
  /** The token of the story's first page. */
  readonly start: FlowToken;
  /** The place of a block in the flow, or -1 when this version does not hold it. O(log n). */
  positionOf(block: string): number;
  /** Less than zero when `left` comes first. Both blocks are in this version. */
  compare(left: FlowToken, right: FlowToken): number;
  /** A start at the first block at or after a position, for a place whose block went. */
  tokenAt(position: number): FlowToken;
  /** One page at the place that the pages before it give it. */
  fill(start: FlowToken, counts: PageCounts): PageFill<Content>;
  /** Pages and height between two places, from stored profiles or averages. Null: story end. */
  estimate(from: FlowToken, to: FlowToken | null): Omit<GapEntry, 'kind'>;
}

/** Blocks `[from, to)` of the version before were replaced, removed or given new neighbours. */
export interface FlowChange {
  readonly from: number;
  readonly to: number;
  /** Where the change stands in the next version. Absent: at `from`, as nothing before it moved. */
  readonly now?: number;
}

let nextPage = 1;

export class PageFlow<Content> {
  private sequence: PersistentSequence<FlowEntry<Content>, PageSums>;
  /** The frontier of a version. It is asked for a few times between two steps. */
  private front: { readonly of: unknown; readonly at: number } = { of: null, at: -1 };

  /** `of`: goes on from the pages of another flow, which keeps them. */
  constructor(
    private source: FlowSource<Content>,
    of?: PageFlow<Content>
  ) {
    this.sequence =
      of?.sequence ??
      PersistentSequence.from(PAGE_SUMS as unknown as Measure<FlowEntry<Content>, PageSums>, [
        { kind: 'gap', ...source.estimate(source.start, null) },
      ]);
  }

  /** The current version. A reader may keep it; later steps make new ones. */
  get entries(): PersistentSequence<FlowEntry<Content>, PageSums> {
    return this.sequence;
  }

  get settled(): boolean {
    return unsettledIn(this.sequence.summary) === 0;
  }

  /** The first entry that is not settled, or -1. Everything before it is final. */
  frontier(): number {
    if (this.front.of !== this.sequence)
      this.front = {
        of: this.sequence,
        at: this.sequence.find((sums) => unsettledIn(sums) > 0)?.index ?? -1,
      };
    return this.front.at;
  }

  /**
   * Go on with another version of the story. `changes` are places in the version before. The
   * cost is the pages that read the changed blocks. `holds`: the page as it is now, where one that
   * read them needs no filling.
   */
  follow(
    source: FlowSource<Content>,
    changes: readonly FlowChange[],
    holds?: (page: PageEntry<Content>, counts: PageCounts) => PageEntry<Content> | null
  ): void {
    const before = this.source;
    for (const change of changes) {
      const first = this.firstPageReading(before, change.from);
      for (let at = first; at < this.sequence.size; at += 1) {
        const entry = this.sequence.get(at)!;
        if (entry.kind === 'gap') continue;
        if (this.readsFrom(before, entry) > Math.max(change.from, change.to - 1)) break;
        if (entry.dirty) continue;
        const held = holds?.(entry, countsAfter(this.sequence.before(at)));
        if (held !== entry) this.put(at, held ?? { ...entry, dirty: true });
      }
    }
    this.source = source;
    // A page after a gap keeps its own start, so that start must still exist.
    for (const change of changes) {
      const first = this.firstPageReading(before, change.from);
      for (let at = first; at < Math.min(this.sequence.size, first + 3); at += 1) {
        const entry = this.sequence.get(at)!;
        if (entry.kind === 'page' && !this.exists(entry.start))
          this.put(at, { ...entry, start: source.tokenAt(change.now ?? change.from), dirty: true });
      }
    }
    if (this.sequence.size === 0) this.addGap(0, source.start, null);
  }

  /**
   * Fill one page: the first unsettled one at or after `from`. Answers its index, or -1 when
   * nothing there is open. Steps from another place than the start can be provisional: the
   * page stays marked as open only when a later step finds that it starts elsewhere.
   */
  step(from = 0): number {
    let at = from;
    if (at === 0) at = this.frontier();
    else while (at < this.sequence.size && !this.isOpen(at)) at += 1;
    if (at < 0 || at >= this.sequence.size) return -1;
    let start = this.startOf(at);
    while (at > 0 && !this.exists(start)) start = this.startOf((at -= 1));
    const entry = this.sequence.get(at)!;
    const page = this.source.fill(start, countsAfter(this.sequence.before(at)));
    if (sameFlowToken(page.start, page.end)) throw new Error('A page must place something.');
    const filled: PageEntry<Content> = {
      ...page,
      kind: 'page',
      id: entry.kind === 'page' ? entry.id : `p${nextPage++}`,
      dirty: false,
    };
    this.putPage(at, filled, entry.kind === 'gap');
    return at;
  }

  /** Mark the pages that are not right at their place. Answers whether there is one. */
  recheck(holds: (page: PageEntry<Content>, counts: PageCounts) => boolean): boolean {
    let found = false;
    for (let at = 0; at < this.sequence.size; at += 1) {
      const entry = this.sequence.get(at)!;
      if (entry.kind === 'gap' || entry.dirty) continue;
      if (holds(entry, countsAfter(this.sequence.before(at)))) continue;
      this.put(at, { ...entry, dirty: true });
      found = true;
    }
    return found;
  }

  /** Lay out from `token` inside a gap, before the pages between are known. Answers its index. */
  open(token: FlowToken): number {
    for (let at = 0; at < this.sequence.size; at += 1) {
      const entry = this.sequence.get(at)!;
      if (entry.kind !== 'gap') continue;
      const next = this.sequence.get(at + 1);
      const start = this.startOf(at);
      if (next?.kind === 'page' && this.source.compare(next.start, token) <= 0) continue;
      if (this.source.compare(token, start) <= 0) return at;
      const page = this.source.fill(token, countsAfter(this.sequence.before(at + 1)));
      const island: PageEntry<Content> = {
        ...page,
        kind: 'page',
        id: `p${nextPage++}`,
        dirty: false,
      };
      this.sequence = this.sequence.splice(at, at + 1, [
        { kind: 'gap', ...this.source.estimate(start, token) },
        { kind: 'gap', ...this.source.estimate(token, next?.kind === 'page' ? next.start : null) },
      ]);
      this.putPage(at + 1, island, true);
      return at + 1;
    }
    return -1;
  }

  private putPage(at: number, page: PageEntry<Content>, intoGap: boolean): void {
    // Entries after the page that start before its end hold content the page now holds.
    let end = intoGap ? at : at + 1;
    const over = endsFlow(page.end);
    while (end < this.sequence.size) {
      const next = this.sequence.get(end)!;
      if (next.kind === 'page' && !over && this.exists(next.start))
        if (this.source.compare(next.start, page.end) >= 0) break;
      end += 1;
    }
    // Blocks between the page and a later start need pages of their own. The later page stays:
    // it is the place where the flow can come back into step.
    const next = this.sequence.get(end);
    const follows = next?.kind === 'page' ? next : undefined;
    const joins = follows !== undefined && sameFlowToken(follows.start, page.end);
    const between =
      follows === undefined ||
      (this.exists(follows.start) && this.source.compare(follows.start, page.end) > 0);
    const added: FlowEntry<Content>[] = [page];
    if (!over && !joins && between)
      added.push({ kind: 'gap', ...this.source.estimate(page.end, follows?.start ?? null) });
    // The same place with other carried content: that page has to be filled again.
    const marksNext = follows !== undefined && !joins && !between && !follows.dirty;
    if (marksNext) added.push({ ...follows, dirty: true });
    this.sequence = this.sequence.splice(at, marksNext ? end + 1 : end, added);
  }

  private isOpen(at: number): boolean {
    const entry = this.sequence.get(at)!;
    if (entry.kind === 'gap' || entry.dirty) return true;
    return readsWrongParity(entry, countsAfter(this.sequence.before(at)));
  }

  private startOf(at: number): FlowToken {
    if (at === 0) return this.source.start;
    const before = this.sequence.get(at - 1)!;
    if (before.kind === 'page') return before.end;
    const entry = this.sequence.get(at)!;
    if (entry.kind === 'page') return entry.start;
    throw new Error('Two gaps follow each other.');
  }

  private exists(token: FlowToken): boolean {
    return token.at === null || this.source.positionOf(token.at.block) >= 0;
  }

  private readsFrom(source: FlowSource<Content>, page: PageEntry<Content>): number {
    return page.reads.from === null ? -1 : source.positionOf(page.reads.from);
  }

  /** The first page whose look-ahead reaches a place. Pages read in order, so halving finds it. */
  private firstPageReading(source: FlowSource<Content>, position: number): number {
    const reaches = (at: number): boolean => {
      for (let near = at; near < this.sequence.size; near += 1) {
        const entry = this.sequence.get(near)!;
        if (entry.kind === 'gap') continue;
        const to = entry.reads.to === null ? Infinity : source.positionOf(entry.reads.to);
        return to < 0 || to >= position;
      }
      return true;
    };
    let low = 0;
    let high = this.sequence.size;
    while (low < high) {
      const middle = (low + high) >> 1;
      if (reaches(middle)) high = middle;
      else low = middle + 1;
    }
    return low;
  }

  private put(at: number, entry: FlowEntry<Content>): void {
    this.sequence = this.sequence.replace(at, entry);
  }

  private addGap(at: number, from: FlowToken, to: FlowToken | null): void {
    this.sequence = this.sequence.splice(at, at, [
      { kind: 'gap', ...this.source.estimate(from, to) },
    ]);
  }
}
