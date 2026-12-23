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
  /** The page it stands on, and whether nothing stands above it there. */
  readonly page: number;
  readonly opensPage: boolean;
}

export interface RecordSource {
  neighboursOf(position: number): PartNeighbours;
  /**
   * Null for a part that the page shows elsewhere, as endnotes in their area. `before` is the
   * record of the same part at another height, when only that differs.
   */
  fragment(part: PlacedPart, before?: BlockFragmentRecord | null): BlockFragmentRecord | null;
  /** The record of a page with its fragments. */
  page(index: number, fragments: readonly BlockFragmentRecord[], content: PageContent): PageRecord;
}

interface MadePart {
  readonly part: PlacedPart;
  readonly fragment: BlockFragmentRecord | null;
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

/** At most the height on the page differs. */
const sameButHeight = (left: PlacedPart, right: PlacedPart): boolean =>
  left.block === right.block &&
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

export class PageRecords {
  /** Up to the count of the last update by their index, then those that can still stand. */
  private pages: readonly MadePage[] = [];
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
        old.record.index === index &&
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
          this.kept += 1;
          made[index] = old;
          records[index] = old.record;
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
      for (const [at, placed] of places.entries()) {
        const position = nextPosition(flow, placed.block, parts[at - 1]?.part.position);
        const block = flow.blockAt(position)!;
        const same = old?.parts[at] ?? others.replaced(placed);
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
          page: index,
          opensPage: at === 0,
        };
        const isMoved = same !== undefined && sameButHeight(same.part, part);
        if (isMoved && same.part.placed.y === placed.y) {
          parts.push({ part, fragment: same.fragment });
          continue;
        }
        this.made += 1;
        const fragment = source.fragment(part, isMoved && sameShell ? same.fragment : null);
        if (isMoved && sameShell && same.part.page === index && same.fragment && fragment)
          rememberMoved(same.fragment, fragment);
        if (same?.fragment?.kind === 'table' && fragment?.kind === 'table')
          carryTableFragmentFacts(same.fragment, fragment);
        parts.push({ part, fragment });
      }
      const fragments = parts.flatMap(({ fragment }) => fragment ?? []);
      const filled = source.page(index, fragments, content);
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
      // At their index where they can be. Replaced pages last: a newer one has the better parts.
      for (let at = end; at < before.length; at += 1) keep(at);
      for (let at = 0; at < Math.min(end, before.length); at += 1)
        if (before[at]!.content !== pages[at]!.content) keep(at);
    }
    this.pages = made;
    this.spans = spans;
    let isSame = records.length === this.records.length;
    for (let at = 0; isSame && at < records.length; at += 1)
      isSame = records[at] === this.records[at];
    if (!isSame) this.records = records;
    return this.records;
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
      if (
        flow.blockAt(position) !== part.block ||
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
  private parts: Map<string, MadePart[]> | null = null;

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

  /** The part of a page that no longer stands which starts where `placed` does. */
  replaced(placed: PlacedBox): MadePart | undefined {
    this.parts ??= this.replacedParts();
    return this.parts.get(placed.block)?.find(({ part }) => sameStart(part.placed, placed));
  }

  /** By block. Of two parts with one start, that of the newer page stands first. */
  private replacedParts(): Map<string, MadePart[]> {
    const found = new Map<string, MadePart[]>();
    const stays = new Set<PageContent>();
    for (let at = 0; at < this.now.length; at += 1) {
      const { content } = this.now[at]!;
      if (content !== this.before[at]?.content) stays.add(content);
    }
    for (let at = 0; at < this.before.length; at += 1) {
      const { content, parts } = this.before[at]!;
      if (content === this.now[at]?.content || stays.has(content)) continue;
      for (const made of parts) {
        const own = found.get(made.part.placed.block);
        if (own) own.push(made);
        else found.set(made.part.placed.block, [made]);
      }
    }
    return found;
  }
}
