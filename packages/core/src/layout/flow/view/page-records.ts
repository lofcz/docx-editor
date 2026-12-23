// The records of today's pages, made from the pages of the flow.
//
// A page that was not filled again keeps its record, and a part that stands where it stood keeps
// its fragment, so paint and caret see only what changed.

import { changedRun, type BlockRun } from '../../block-run.ts';
import type { BlockFragmentRecord, PageRecord } from '../../semantic-records.ts';
import { carryTableFragmentFacts } from '../../table-fragment-facts.ts';
import { sameFlowPlace } from '../flow-token.ts';
import type { FlowBlock, PageContent, PlacedBox } from '../page-filler.ts';
import type { StoryFlow, StoryPage } from '../story-flow.ts';
import { rememberMoved } from './same-content.ts';

/** What a fragment shows of the blocks beside it. */
export interface PartNeighbours {
  readonly continuesAbove: boolean;
  readonly continuesBelow: boolean;
  readonly fillContinuesAbove: boolean;
  readonly fillContinuesBelow: boolean;
}

export interface PlacedPart {
  readonly block: FlowBlock;
  /** The place of the block in the story. */
  readonly position: number;
  readonly placed: PlacedBox;
  /** The number of the part among the parts of its block. */
  readonly index: number;
  readonly neighbours: PartNeighbours;
  /** Nothing stands above it on its page. */
  readonly opensPage: boolean;
}

export interface RecordSource {
  neighboursOf(position: number): PartNeighbours;
  /**
   * Null for a part that the page shows elsewhere, as endnotes in their area. `page` is the index
   * of the page, and `before` the record of the same part at another height, when only that differs.
   */
  fragment(
    part: PlacedPart,
    page: number,
    before?: BlockFragmentRecord | null
  ): BlockFragmentRecord | null;
  /** The record of a page with its fragments. */
  page(index: number, fragments: readonly BlockFragmentRecord[], content: PageContent): PageRecord;
}

interface MadePart {
  readonly part: PlacedPart;
  readonly fragment: BlockFragmentRecord | null;
  /** All parts of its page. A page that only goes to another index keeps this list. */
  readonly onPage: readonly MadePart[];
}

interface MadePage {
  readonly content: PageContent;
  readonly parts: readonly MadePart[];
  readonly record: PageRecord;
}

function sameNeighbours(left: PartNeighbours, right: PartNeighbours): boolean {
  return (
    left === right ||
    (left.continuesAbove === right.continuesAbove &&
      left.continuesBelow === right.continuesBelow &&
      left.fillContinuesAbove === right.fillContinuesAbove &&
      left.fillContinuesBelow === right.fillContinuesBelow)
  );
}

/** The same lines or rows with the same room around them, wherever they stand on the page. */
function sameShape(left: PlacedBox, right: PlacedBox): boolean {
  if (left === right) return true;
  // The rows on one page of a table that breaks belong to that page, as do lines beside a float.
  // They are the same object when the table was not laid out again there.
  if (left.from.row || right.from.row || left.to?.row || right.to?.row)
    return (
      left.rows !== null &&
      left.rows === right.rows &&
      left.y === right.y &&
      left.column === right.column &&
      sameFlowPlace(left.from, right.from) &&
      sameFlowPlace(left.to, right.to)
    );
  return (
    left.beside === right.beside &&
    (!(left.ownRows || right.ownRows) || left.rows === right.rows) &&
    left.column === right.column &&
    left.keptBelow === right.keptBelow &&
    left.spaceBefore === right.spaceBefore &&
    left.opensWith === right.opensWith &&
    left.ruleRoom === right.ruleRoom &&
    left.closesWithRule === right.closesWithRule &&
    left.outOfFlow === right.outOfFlow &&
    left.from.offset === right.from.offset &&
    left.from.skipped === right.from.skipped &&
    left.to?.offset === right.to?.offset &&
    left.to?.skipped === right.to?.skipped
  );
}

/** Parts of one block that start at the same place of it. */
const sameStart = ({ from: left }: PlacedBox, { from: right }: PlacedBox): boolean =>
  left.offset === right.offset &&
  (left.skipped ?? 0) === (right.skipped ?? 0) &&
  left.row?.row === right.row?.row;

/** The place of a block. Most blocks of a page stand right after the one before them. */
function nextPosition(flow: StoryFlow, block: string, before: number | undefined): number {
  if (before !== undefined && flow.blockAt(before + 1)?.id === block) return before + 1;
  return flow.positionOf(block);
}

/**
 * What a part shows of its block is the same. A table shows its rows on the page and no more, so
 * other text in the rows of another page leaves it.
 */
const showsSame = (left: PlacedPart, right: Pick<PlacedPart, 'block' | 'placed'>): boolean =>
  left.block === right.block ||
  (left.block.id === right.block.id &&
    !!left.placed.rows &&
    left.placed.rows === right.placed.rows);

/** At most the height on the page differs. */
const sameButHeight = (left: PlacedPart, right: PlacedPart): boolean =>
  showsSame(left, right) &&
  left.index === right.index &&
  left.opensPage === right.opensPage &&
  sameShape(left.placed, right.placed) &&
  sameNeighbours(left.neighbours, right.neighbours);

/** Where the first and the last block of each page stand in the last whole version. */
interface Spans {
  readonly first: number[];
  readonly last: number[];
}

/** The place of a page made after the last whole version: the flow is asked for it. */
const UNKNOWN = -1;

const sameEach = (left: readonly unknown[], right: readonly unknown[]): boolean =>
  left.length === right.length && left.every((item, at) => item === right[at]);

/**
 * A page that only goes to another index keeps the list of its blocks. What readers know of the
 * text of a page is kept with that list.
 */
const keepList = (page: PageRecord, before: PageRecord['fragments'] | undefined): PageRecord =>
  before && before !== page.fragments && sameEach(before, page.fragments)
    ? { ...page, fragments: before }
    : page;

/**
 * Two versions of a page with the same fragments and drawings, and the same boxes around them.
 * Notes are laid beside the record: a page has to hold the same footnotes, and no endnotes.
 */
function samePage(old: MadePage, content: PageContent, right: PageRecord): boolean {
  const { record: left } = old;
  if (old.content.notes !== content.notes) return false;
  if (JSON.stringify(old.content.area) !== JSON.stringify(content.area)) return false;
  if (!sameEach(left.fragments, right.fragments)) return false;
  if (!sameEach(left.anchoredDrawings ?? [], right.anchoredDrawings ?? [])) return false;
  const rest = ({ fragments: _text, anchoredDrawings: _drawings, ...own }: PageRecord): string =>
    JSON.stringify(own);
  return rest(left) === rest(right);
}

/** The blocks of `run` that the later version does not hold. */
function blocksGone(
  before: readonly FlowBlock[],
  after: readonly FlowBlock[],
  { from, before: end, after: last }: BlockRun
): ReadonlySet<string> {
  const gone = new Set<string>();
  for (let at = from; at < end; at += 1) gone.add(before[at]!.id);
  for (let at = from; at < last; at += 1) gone.delete(after[at]!.id);
  return gone;
}

/**
 * The last part made of each block, by its start: a page that is filled again takes the parts of
 * the pages that stood there. A part is found by its block, so nobody reads the other pages.
 */
class KnownParts {
  private readonly byBlock = new Map<string, MadePart[]>();
  /** The blocks with a new part since the last whole version. */
  private readonly renewed = new Set<string>();

  constructor(pages: readonly MadePage[]) {
    for (const { parts } of pages) for (const made of parts) this.add(made);
    this.renewed.clear();
  }

  /** The part that starts where `placed` does. */
  find(placed: PlacedBox): MadePart | undefined {
    return this.byBlock.get(placed.block)?.find(({ part }) => sameStart(part.placed, placed));
  }

  add(made: MadePart): void {
    const { placed } = made.part;
    this.renewed.add(placed.block);
    const own = this.byBlock.get(placed.block);
    if (!own) {
      this.byBlock.set(placed.block, [made]);
      return;
    }
    const at = own.findIndex(({ part }) => sameStart(part.placed, placed));
    if (at < 0) own.push(made);
    else own[at] = made;
  }

  /**
   * Go on with `pages` in place of `others`, whose parts these are. The two are versions of one
   * story, so only the pages that they do not share are read.
   */
  turnTo(pages: readonly MadePage[], others: readonly MadePage[]): void {
    const [here, there] = [pages, others].map((list) => new Set(list.map(({ parts }) => parts)));
    for (const { parts } of others)
      if (!here!.has(parts)) for (const { part } of parts) this.renewed.add(part.placed.block);
    for (const { parts } of pages)
      if (!there!.has(parts)) for (const made of parts) this.add(made);
  }

  /** All `pages` stand: forget the parts that none of them holds, and the blocks that went. */
  settle(pages: readonly MadePage[], went: Iterable<string>): void {
    for (const block of went) this.byBlock.delete(block);
    const standing = new Set(pages.map(({ parts }) => parts));
    for (const block of this.renewed) {
      const own = this.byBlock.get(block);
      if (!own) continue;
      const held = own.filter(({ onPage }) => standing.has(onPage));
      if (held.length === 0) this.byBlock.delete(block);
      else if (held.length < own.length) this.byBlock.set(block, held);
    }
    this.renewed.clear();
  }
}

export class PageRecords {
  /** Up to the count of the last update by their index, then those that can still stand. */
  private pages: readonly MadePage[] = [];
  /** Null in a copy until it goes on, and in the records that another version took over from. */
  private parts: KnownParts | null = null;
  private spans: Spans = { first: [], last: [] };
  private records: readonly PageRecord[] = [];
  /** The blocks of the last whole version. */
  private blocks: readonly FlowBlock[] = [];
  /** The last update made the records of every page, so all of them are of one version. */
  private wasWhole = false;

  /** Pages of the last update with the record they had. */
  kept = 0;
  /** Fragments made since the owner set it to 0. */
  made = 0;

  /** The same records, for a version to go on from while this object stays with its own. */
  copy(): PageRecords {
    const copy = new PageRecords();
    copy.pages = this.pages;
    copy.spans = this.spans;
    copy.records = this.records;
    copy.blocks = this.blocks;
    copy.wasWhole = this.wasWhole;
    return copy;
  }

  /** Go on in place of `other`, which gives away what it knows of the parts of the pages. */
  takeOver(other: PageRecords): void {
    if (!other.parts) return;
    this.parts = other.parts;
    other.parts = null;
    this.parts.turnTo(this.pages, other.pages);
  }

  /**
   * The records of the first `count` pages of `flow`, in order. Without `sameShell` every page is
   * new. Until every page stands, the earlier records are kept: a page after them can still
   * stand, and a part of a replaced page can go on to a page that is not filled yet.
   */
  update(
    flow: StoryFlow,
    source: RecordSource,
    sameShell: boolean,
    count: number
  ): readonly PageRecord[] {
    const pages = flow.pages();
    const before = this.pages;
    const knownParts = (this.parts ??= new KnownParts(before));
    const { first: firsts, last: lasts } = this.spans;
    // A block outside the changed run is the same, and so are its neighbours beside that run.
    const run = changedRun(this.blocks, flow.blocks);
    const moved = run.after - run.before;
    // Behind a place that no page holds yet, others can still stand.
    const isWhole = flow.settled && count >= pages.length;
    const ofOneVersion = this.wasWhole;
    this.wasWhole = isWhole;
    // What stood in the last whole update can still stand behind a part of the pages.
    const earlier = this.blocks;
    if (isWhole) this.blocks = flow.blocks;
    let near: ReadonlySet<string> | null = null;
    const end = Math.min(count, pages.length);
    const others = new OtherPages(before, pages);
    /** The earlier pages after `end`, or with another content, that stand among the first ones. */
    const taken = new Set<number>();
    const made = before.slice(0, end);
    const records = this.records.slice(0, end);
    const spans: Spans = { first: firsts.slice(0, end), last: lasts.slice(0, end) };
    this.kept = 0;
    for (let index = 0; index < end; index += 1) {
      const { content } = pages[index]!;
      const { placed: places } = content;
      const above = made[index - 1]?.parts;
      const last = above && above.length > 0 ? above[above.length - 1]!.part : undefined;
      // The number of the first part: it goes on with a block of the page before, or is 0.
      const first =
        last && places.length > 0 && last.placed.block === places[0]!.block ? last.index + 1 : 0;
      let was: number | undefined = index;
      if (before[index]?.content !== content) {
        was = others.indexOf(content);
        if (was !== undefined) taken.add(was);
      }
      const old = was === undefined ? undefined : before[was];
      if (
        sameShell &&
        old !== undefined &&
        (old.parts.length > 0 ? old.parts[0]!.part.index : 0) === first
      ) {
        const [from, to] = [firsts[was!]!, lasts[was!]!];
        const reached =
          from === UNKNOWN || to === UNKNOWN
            ? this.reaches(flow, run, content)
            : from <= run.before && to >= run.from - 1;
        // Pages made since the last whole version can hold blocks that this run does not name.
        if (ofOneVersion) near ??= this.blocksNear(flow, run, earlier);
        if (!reached || this.stands(flow, source, old, near)) {
          const stays = old.record.index === index;
          if (stays) this.kept += 1;
          const own = stays ? old : this.moveTo(index, old, source);
          made[index] = own;
          records[index] = own.record;
          // Behind the changed run the places move with it. In the run they are not known.
          const known = !isWhole || from >= run.before || to < run.from;
          const by = isWhole && known && from >= run.before && from !== UNKNOWN ? moved : 0;
          spans.first[index] = known ? from + by : UNKNOWN;
          spans.last[index] = known ? to + by : UNKNOWN;
          if (isWhole && (spans.first[index] === UNKNOWN || spans.last[index] === UNKNOWN))
            this.locate(flow, content, spans, index);
          continue;
        }
      }
      const parts: MadePart[] = [];
      const add = (own: MadePart): void => {
        parts.push(own);
        knownParts.add(own);
      };
      for (const [at, placed] of places.entries()) {
        const position = nextPosition(flow, placed.block, parts[at - 1]?.part.position);
        const block = flow.blockAt(position)!;
        const same = old?.parts[at] ?? knownParts.find(placed);
        const isBesideRun = position >= run.from - 1 && position <= run.after;
        const part: PlacedPart = {
          block,
          position,
          placed,
          // A block that goes on in the next column has more than one part on the page.
          index:
            at === 0
              ? first
              : places[at - 1]!.block === placed.block
                ? parts[at - 1]!.part.index + 1
                : 0,
          neighbours:
            ofOneVersion && !isBesideRun && same?.part.block === block
              ? same.part.neighbours
              : source.neighboursOf(position),
          opensPage: at === 0,
        };
        const isMoved = same !== undefined && sameButHeight(same.part, part);
        if (isMoved && same.part.placed.y === placed.y) {
          add({ part, fragment: same.fragment, onPage: parts });
          continue;
        }
        this.made += 1;
        const fragment = source.fragment(part, index, isMoved && sameShell ? same.fragment : null);
        const stoodHere = same !== undefined && same.onPage === before[index]?.parts;
        if (isMoved && sameShell && stoodHere && same.fragment && fragment)
          rememberMoved(same.fragment, fragment);
        if (same?.fragment?.kind === 'table' && fragment?.kind === 'table')
          carryTableFragmentFacts(same.fragment, fragment);
        add({ part, fragment, onPage: parts });
      }
      const fragments = parts.flatMap(({ fragment }) => fragment ?? []);
      const filled = keepList(source.page(index, fragments, content), old?.record.fragments);
      // A page is filled again also for a line below it that it only looked at.
      const stood = sameShell ? before[index] : undefined;
      const inText = fragments.length === parts.length;
      const record = stood && inText && samePage(stood, content, filled) ? stood.record : filled;
      made[index] = { content, parts, record };
      records[index] = record;
      const [opening, closing] = [parts[0]?.part, parts[parts.length - 1]?.part];
      spans.first[index] = isWhole ? (opening?.position ?? Infinity) : UNKNOWN;
      spans.last[index] = isWhole ? (closing?.position ?? -Infinity) : UNKNOWN;
    }
    if (!isWhole && sameShell) {
      const keep = (at: number): void => {
        if (taken.has(at)) return;
        made.push(before[at]!);
        spans.first.push(firsts[at]!);
        spans.last.push(lasts[at]!);
      };
      // At their index where they can be, then those that stand at another one.
      for (let at = end; at < Math.min(before.length, pages.length); at += 1) keep(at);
      const isShifted = (at: number): boolean => before[at]!.content !== pages[at]?.content;
      const still = new Set<PageContent>();
      for (let at = end; at < pages.length; at += 1)
        if (at >= before.length || isShifted(at)) still.add(pages[at]!.content);
      for (let at = 0; still.size > 0 && at < before.length; at += 1)
        if ((at < end || at >= pages.length) && still.has(before[at]!.content)) keep(at);
    }
    this.pages = made;
    this.spans = spans;
    if (isWhole) knownParts.settle(made, blocksGone(earlier, flow.blocks, run));
    let isSame = records.length === this.records.length;
    for (let at = 0; isSame && at < records.length; at += 1)
      isSame = records[at] === this.records[at];
    if (!isSame) this.records = records;
    return this.records;
  }

  /** The page at another index. Its text and all that it shows of its blocks stay. */
  private moveTo(index: number, page: MadePage, source: RecordSource): MadePage {
    const text = page.parts.flatMap(({ fragment }) => fragment ?? []);
    const record = source.page(index, text, page.content);
    return { ...page, record: keepList(record, page.record.fragments) };
  }

  /** Write down where a page stands that was made or changed before all pages stood. */
  private locate(flow: StoryFlow, { placed }: PageContent, spans: Spans, index: number): void {
    const [first, last] = [placed[0], placed[placed.length - 1]];
    spans.first[index] = first ? flow.positionOf(first.block) : Infinity;
    spans.last[index] = last ? flow.positionOf(last.block) : -Infinity;
  }

  /** A block of the changed run, or one beside it, stands on the page. */
  private reaches(flow: StoryFlow, run: BlockRun, { placed }: PageContent): boolean {
    return (
      placed.length > 0 &&
      flow.positionOf(placed[0]!.block) <= run.after &&
      flow.positionOf(placed[placed.length - 1]!.block) >= run.from - 1
    );
  }

  /** The blocks that changed, went or came, and those beside them. */
  private blocksNear(
    flow: StoryFlow,
    run: BlockRun,
    earlier: readonly FlowBlock[]
  ): ReadonlySet<string> {
    const ids = new Set<string>();
    for (let at = Math.max(0, run.from - 1); at <= run.after; at += 1) {
      const block = flow.blockAt(at);
      if (block) ids.add(block.id);
    }
    for (let at = run.from; at < run.before; at += 1) ids.add(earlier[at]!.id);
    return ids;
  }

  /** The page shows the same blocks, with the same neighbours. Only blocks `near` can differ, when given. */
  private stands(
    flow: StoryFlow,
    source: RecordSource,
    { parts }: MadePage,
    near: ReadonlySet<string> | null
  ): boolean {
    for (const { part } of parts) {
      if (near && !near.has(part.placed.block)) continue;
      const position = flow.positionOf(part.placed.block);
      const block = flow.blockAt(position);
      if (
        !block ||
        !showsSame(part, { block, placed: part.placed }) ||
        !sameNeighbours(source.neighboursOf(position), part.neighbours)
      )
        return false;
    }
    return true;
  }
}

/** The earlier pages that do not stand at their index, read when one of them is asked for. */
class OtherPages {
  private indexes: Map<PageContent, number> | null = null;

  constructor(
    private readonly before: readonly MadePage[],
    private readonly now: readonly StoryPage[]
  ) {}

  indexOf(content: PageContent): number | undefined {
    if (!this.indexes) {
      this.indexes = new Map();
      for (let at = 0; at < this.before.length; at += 1) {
        const { content: own } = this.before[at]!;
        if (own !== this.now[at]?.content && !this.indexes.has(own)) this.indexes.set(own, at);
      }
    }
    return this.indexes.get(content);
  }
}
