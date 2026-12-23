// Runs text down one column: the blocks in order, up to the first line that does not fit, moved
// back where a keep rule wants it.
//
// The run goes forward once and never places a block again. A rule that needs to know what comes
// looks ahead, at most as far as a page is high. So the result follows from the token, the
// blocks and the region, and the work from the column.

import { adjustedBreakIndex, shortestOpeningLines } from '../../pagination-keeps.ts';
import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import { isOutOfFlowFragment } from '../../fragment-flow.ts';
import { LINE_FLAGS, type LineProfile, type ParagraphProfile } from '../../boxes/block-box.ts';
import type { TableProfile } from '../../boxes/block-box.ts';
import type { FlowPlace, FlowToken } from '../flow-token.ts';
import type { FlowBlock, PageContent, PlacedBox, SectionFlow } from '../page-filler.ts';
import { keepsWithNext, paragraphOf, type BlockReader } from './block-reader.ts';
import { chainNeed, chainTailLines, openingAfter, type ChainSource } from './keep-chain.ts';
import type { TableBeside } from './floats/table-beside.ts';
import type { PositionedRun } from './floats/table-positioned.ts';
import type { RowReference } from './table-notes.ts';
import type { FlowRules } from './flow-rules.ts';
import { plainTextOf } from './plain-text.ts';
import {
  breaksAfter,
  holdsOnlyBreaks,
  lineAt,
  lineCount,
  lineFit,
  lineFrom,
  linesHeight,
  openingEnd,
  opensWithBreak,
  placeOf,
  sharesBorders,
} from './line-runs.ts';
import type { ColumnFill, ColumnRegion, PageRoom } from './page-parts.ts';
import { breaksBefore, collapses, dropsSpaceBelowTable, sectionMarkOf } from './section-mark.ts';
import { holdsLineOverFloat, type TablePlaced, type TableRules } from './table-parts.ts';

type Retreat = PageContent['retreats'][number];
type Ended = Pick<ColumnFill, 'end' | 'why'>;

/** The text run of one document: as `FillColumn`, over the reader of the page. */
export const columnFiller =
  (rules: FlowRules, tables: TableRules | null = null) =>
  (start: FlowToken, reader: BlockReader, region: ColumnRegion, room: PageRoom): ColumnFill =>
    new ColumnRun(rules, tables, reader, region, room).run(start);

const token = (at: FlowPlace | null, spaceAfter = 0, opensSection = false): FlowToken => ({
  at,
  spaceAfter,
  opensSection,
  notes: [],
  floats: [],
});

const startOf = ({ id, box: { profile } }: FlowBlock): FlowPlace => ({
  block: id,
  offset: profile.kind === 'paragraph' ? (profile.lines.offsets[0] ?? 0) : 0,
});

/** The room above the first line of a paragraph, and what opens it. */
type Opening = Pick<PlacedBox, 'spaceBefore' | 'opensWith' | 'ruleRoom'>;
/** Room that lacks this much does not hold a row. */
const LESS = 0.01;
const NO_OPENING: Opening = { spaceBefore: 0, opensWith: null, ruleRoom: 0 };

type HostRoom = NonNullable<FlowBlock['room']>;
const NO_ROOM: HostRoom = { top: 0, after: 0, bottom: 0 };

/** Two heights that differ by less are the same height. */
const SAME_HEIGHT = 0.01;

/**
 * Whether a page break stands in the text, not only before it. The space after such a paragraph
 * does not join with the space before the next one.
 */
function breaksInText(lines: LineProfile): boolean {
  let last = lineCount(lines) - 1;
  while (last >= 0 && !breaksAfter(lines, last)) last -= 1;
  return last >= 0 && !holdsOnlyBreaks(lines, 0, last + 1);
}

const rowsOf = ({ part }: TablePlaced): PlacedBox['rows'] | null => part?.rows ?? null;

class ColumnRun {
  private readonly placed: PlacedBox[] = [];
  private readonly retreats: Retreat[] = [];
  private readonly chains: ChainSource;
  private readonly flow: SectionFlow;
  private y: number;
  /** Where the text ends for the bottom margin: without the spacing below its last line. */
  private fitBottom = 0;
  /** Below the last rows. They can stand past the room that notes from earlier pages leave. */
  private rowsEnd = 0;
  /**
   * Where text could end when the chain above the current block was placed (`w:keepNext`), or
   * null when no chain stands there or when it opens the page.
   */
  private chainBottom: number | null = null;
  /** Below the last part, with the space after it. */
  private lowest: number;
  /** Space after the last block that still joins the space before the next one. */
  private after = 0;
  private opensSection = false;
  private breaksAnew = false;
  private above: FlowBlock | undefined;

  constructor(
    private readonly rules: FlowRules,
    private readonly tables: TableRules | null,
    private readonly reader: BlockReader,
    private readonly region: ColumnRegion,
    private readonly room: PageRoom
  ) {
    this.y = this.lowest = region.top;
    const { section, bottom, top } = region;
    this.flow = reader.facts.section(section);
    this.chains = {
      reader,
      section,
      rules,
      tables,
      page: region.opensPage ? bottom - top : bottom,
      fitsColumn: this.flow.columns.length > 1,
      linesAhead: (block, left) =>
        room.floats?.linesAhead(block, Math.max(0, this.bottom - left), region) ?? null,
      aboveNotes: (hang, after) =>
        room.notes?.cites
          ? (this.obeys('noteAreaHoldsLineSpacing') ? hang : 0) +
            (this.obeys('noteAreaHoldsSpaceAfter') ? after : 0)
          : 0,
    };
  }

  run(start: FlowToken): ColumnFill {
    this.after = start.spaceAfter;
    this.opensSection = start.opensSection;
    // Keeps and borders do not join over a section break, and rows ask for nothing above them.
    const before = start.at?.row ? undefined : this.reader.before;
    this.above = before?.section === this.region.section ? before : undefined;
    const ended: Ended =
      this.tablesGoOn() ??
      (start.at ? this.blocks(start.at) : { end: token(null), why: 'story' as const });
    const { placed, retreats, lowest } = this;
    this.room.notes?.textEnds(this.fitBottom, lowest, this.rowsEnd);
    return { ...ended, placed, retreats, bottom: lowest };
  }

  /** The rows of tables that broke on the page before, with text beside them. */
  private tablesGoOn(): Ended | undefined {
    if (!this.pageIsEmpty) return undefined;
    for (const { block, from } of this.room.floats?.goingOn ?? []) {
      const { profile } = block.box;
      const ended = profile.kind === 'table' ? this.table(block, profile, from) : undefined;
      if (ended) return ended;
    }
    return undefined;
  }

  /** Where text has to end now: above the notes of the page. */
  private get bottom(): number {
    return Math.min(this.region.bottom, this.room.notes?.bottom ?? Infinity);
  }

  /** The page holds nothing yet. A later column can be at its top on a page that holds text. */
  private get pageIsEmpty(): boolean {
    return this.atPageTop && this.region.column === 0;
  }

  /** Nothing stands above on the page, in this region or over it. */
  private get atPageTop(): boolean {
    return this.region.opensPage && this.placed.every(({ rows }) => rows?.floatingWrap);
  }

  private blocks(first: FlowPlace): Ended {
    let from: FlowPlace | null = first;
    for (;;) {
      if (!from) this.plainRun();
      const block = this.reader.peek(1);
      const { floats } = this.room;
      if (block?.section !== this.region.section) {
        this.admitTables('');
        const refills = floats?.settle('', this.y, this.region) === 'refill';
        if (!block) return { end: token(null, this.after), why: refills ? 'refill' : 'story' };
        const end = token(startOf(block), this.after, true);
        return { end, why: refills ? 'refill' : 'section' };
      }
      // On the first line of a page nothing can have moved it.
      if (!from && floats?.bars(block) && !this.pageIsEmpty) {
        this.retreats.push('anchor');
        return { end: token(startOf(block)), why: 'full' };
      }
      this.reader.next();
      // A table that only moved on is asked again whether it stands at its anchor.
      const starts =
        !from ||
        from.row?.carried?.unbroken === true ||
        (!from.row && !from.skipped && from.offset === startOf(block).offset);
      const taken =
        starts && floats?.takes(block, this.y, this.region, this.bottomWith, this.blockBefore);
      if (taken) {
        if (taken === 'cut') [this.after, this.opensSection] = [0, false];
        from = null;
        this.above = block;
        continue;
      }
      if (starts && collapses(block, this.above, this.flow, this.rules)) {
        this.collapsedMark(block);
        from = null;
        this.above = block;
        continue;
      }
      const { profile } = block.box;
      const ended: Ended | undefined =
        profile.kind === 'table'
          ? this.table(block, profile, from)
          : this.paragraphAnew(block, profile, from);
      if (ended) return ended;
      from = null;
      this.above = block;
    }
  }

  /**
   * Places the paragraphs that no page rule asks about, below other text of the page and up to
   * the first one that may not fit. It gives what {@link paragraph} gives for them.
   */
  private plainRun(): void {
    const { reader, region, placed, rules } = this;
    const { floats } = this.room;
    if (floats || this.opensSection || this.atPageTop || keepsWithNext(this.above)) return;
    const { bottom } = this;
    for (;;) {
      const block = reader.peek(1);
      const text = block?.section === region.section ? plainTextOf(block) : null;
      if (!block || !text) return;
      const { before, after } = block.space;
      const spaceBefore = Math.max(before, this.after) - this.after;
      let y = this.y + spaceBefore;
      for (const height of text.heights) y += height;
      if (y + after > bottom) return;
      placed.push({
        ...NO_OPENING,
        spaceBefore,
        block: block.id,
        from: text.from,
        to: null,
        closesWithRule: false,
        column: region.column,
        y: this.y,
      });
      this.fitBottom = y - text.hang;
      this.chainBottom = bottom;
      this.y = this.lowest = y + after;
      this.after = rules.spacesAddUp ? 0 : after;
      reader.next();
      this.above = block;
    }
  }

  /** An empty section mark that takes no room stands where the flow goes on. */
  private collapsedMark(block: FlowBlock): void {
    const { rules } = block.box.profile;
    this.placed.push({
      ...NO_OPENING,
      block: block.id,
      from: startOf(block),
      to: null,
      closesWithRule: false,
      column: this.region.column,
      y: this.y,
      outOfFlow: true,
    });
    // The space before the next section's text joins the space after the mark.
    if (!rules.emptyMark?.hidden) this.after = this.rules.spacesAddUp ? 0 : rules.spaceAfter;
  }

  /**
   * An empty paragraph may cross the bottom margin where nothing of its section comes after it:
   * at the end of a section, or in front of a page break that the file recorded.
   */
  private crossesBottom(block: FlowBlock, line: number): boolean {
    const { emptyMark } = block.box.profile.rules;
    if (!emptyMark || emptyMark.paints) return false;
    const { columns, balances } = this.flow;
    // A section with nothing but its mark is not balanced (`columns/regions.ts`).
    if (sectionMarkOf(block))
      return (!balances || block.opensSection) && this.region.column + 1 === columns.length;
    const end = this.y + line;
    return (
      block.beforeRecordedBreak === true &&
      columns.length === 1 &&
      this.placed.length > 0 &&
      end > this.bottom &&
      end <= this.region.edge
    );
  }

  /** The column ends below the current block, which has `room` below its last line. */
  private afterBlock(why: ColumnFill['why'], room = 0): Ended {
    const block = this.reader.peek(1);
    // The empty mark of the section stays on the sheet that a page break before it ends.
    if (
      why === 'page-break' &&
      this.flow.markJoinsBreak &&
      block?.section === this.region.section &&
      sectionMarkOf(block)
    ) {
      this.reader.next();
      this.after = 0;
      this.y += room;
      this.collapsedMark(block);
      const next = this.reader.peek(1);
      const end = token(next ? startOf(next) : null, this.after, next !== undefined);
      return { end, why: next ? 'section' : 'story' };
    }
    if (!block) return { end: token(null), why };
    return { end: token(startOf(block), 0, block.section !== this.region.section), why };
  }

  private table(
    block: FlowBlock,
    profile: TableProfile,
    from: FlowPlace | null
  ): Ended | undefined {
    if (!this.tables) throw new Error('The filler was made without table rules');
    this.admitTables(block.id);
    if (this.room.floats?.settle(block.id, this.y, this.region) === 'refill')
      return { end: token(startOf(block)), why: 'refill' };
    const { floats, notes } = this.room;
    if (floats && !from?.row) this.y = floats.startOfTable(block, this.y);
    const mark = notes?.mark();
    let beside: TableBeside | null = null;
    let positioned: PositionedRun | null = null;
    const earlier = from?.row?.carried?.since?.pages;
    const wasBeside = earlier?.some((page) => page.beside) === true;
    /** Text goes on beside this part of the table, and does not wait for its last one. */
    let hasText = false;
    const fill = (): TablePlaced => {
      beside = floats?.tableBeside(block, this.region, wasBeside) ?? null;
      positioned = floats?.positionedRun(block, this.y, this.region) ?? null;
      const placed = this.tables!.fill(block, profile, from?.row ? from : null, {
        y: this.y,
        bottom: this.bottom,
        x: this.region.x,
        pageBottom: this.region.bottom,
        notes,
        pageHoldsContent: !this.atPageTop,
        spaceAfter: this.after,
        beside,
        positioned,
        following: (room) => openingAfter(this.chains, 1, room),
      });
      const { part, end } = placed;
      const rows = part?.rows;
      const isPart = !!end?.row || (!!from?.row && !from.row.carried?.unbroken);
      const wrap = (isPart && rows && floats?.textBeside(block, rows, this.region)) || null;
      hasText = wrap !== null;
      if (!part || !rows || !wrap) return placed;
      return { ...placed, part: { ...part, rows: { ...rows, floatingWrap: wrap } } };
    };
    let table = fill();
    for (;;) {
      const answer =
        floats?.anchorTable(block, this.y, table.y, this.region, rowsOf(table)) ?? 'stays';
      if (answer === 'refill') return { end: token(from ?? startOf(block)), why: 'refill' };
      if (answer === 'stays') break;
      notes?.reset(mark);
      table = fill();
    }
    if (table.moved) this.retreats.push('keep');
    if (beside && holdsLineOverFloat(rowsOf(table)?.rows)) this.retreats.push('over');
    if (table.part)
      this.placed.push({
        ...table.part,
        block: block.id,
        column: this.region.column,
        y: this.y,
        ...(beside || positioned ? { ownRows: true as const } : {}),
      });
    this.after = 0;
    this.opensSection = false;
    if (hasText) {
      const { box } = rowsOf(table)!;
      this.lowest = Math.max(this.lowest, box.y + box.height);
      this.rowsEnd = Math.max(this.rowsEnd, box.y + box.height);
      if (table.end) floats!.owe(block, table.end);
      return undefined;
    }
    this.y = this.lowest = table.y;
    this.rowsEnd = this.endOfRows(table) ?? this.rowsEnd;
    if (table.end) return { end: token(table.end), why: table.newPage ? 'page-break' : 'full' };
    return table.endsPage ? this.afterBlock('full') : undefined;
  }

  /** Below the rows of a table on this page. Null for rows that no page can hold. */
  private endOfRows(table: TablePlaced): number | null {
    const rows = rowsOf(table);
    return !rows || isOutOfFlowFragment(rows) ? null : rows.box.y + rows.box.height;
  }

  /**
   * The current block moves on as a whole. Where it keeps with the block above and notes took
   * its room only after that block was placed, the page is filled again: with its text above
   * `limit` the chain finds its place by its own rules. `spent` is the space before the block
   * when it does not come along.
   */
  private movesWhole(end: FlowPlace, limit: number, spent = 0): Ended {
    const { notes } = this.room;
    const { chainBottom } = this;
    if (!notes || chainBottom === null || limit >= chainBottom || !keepsWithNext(this.above))
      return { end: token(end, spent), why: 'full' };
    notes.refillAbove(limit);
    return { end: token(end), why: 'refill' };
  }

  /**
   * The bottom of the least text that has to stay with line `line`, whose bottom is `y`: the
   * lines that the paragraph keeps together, and the opening of a block that it keeps with. Only
   * the line when all that would not fit on a page.
   */
  private leastBelow(profile: ParagraphProfile, from: number, line: number, y: number): number {
    const { lines, rules } = profile;
    const count = lineCount(lines);
    let to = line + 1;
    if (rules.keepLines && from === 0) to = count;
    else if (rules.widowControl) {
      to = Math.min(count, Math.max(to, from + 2));
      if (count - to === 1) to = count;
    }
    const bottom = y + linesHeight(lines, line + 1, to);
    const height = linesHeight(lines, from, to);
    if (height >= this.chains.page) return y;
    if (to < count) return bottom;
    // The space after the last line has to fit above the notes as well.
    if (!rules.keepNext) return bottom + this.reader.peek(0)!.space.after;
    // The blocks that it keeps with, up to the first one that can end the page.
    let total = 0;
    let { after } = this.reader.peek(0)!.space;
    for (let ahead = 1; ; ahead += 1) {
      const block = this.reader.peekIn(this.region.section, ahead);
      const next = paragraphOf(block);
      if (next?.rules.frame) continue;
      if (!block || !next || next.rules.breakBefore) break;
      const { before } = block.space;
      total += this.rules.spacesAddUp ? after + before : Math.max(after, before);
      const end = openingEnd(next.lines, 0);
      const least = shortestOpeningLines(lineCount(next.lines), end, next.rules);
      total += linesHeight(next.lines, 0, least);
      if (height + total >= this.chains.page) return bottom;
      if (least < lineCount(next.lines) || !next.rules.keepNext) break;
      after = block.space.after;
    }
    return bottom + total;
  }

  /** Places a paragraph, once more where its own floats narrow the lines that were placed. */
  private paragraphAnew(
    block: FlowBlock,
    profile: ParagraphProfile,
    from: FlowPlace | null
  ): Ended | undefined {
    const { y, lowest, fitBottom, chainBottom, after, opensSection } = this;
    const [placed, retreats] = [this.placed.length, this.retreats.length];
    const notes = this.room.notes?.mark();
    for (;;) {
      const ended = this.paragraph(block, profile, from);
      if (!this.breaksAnew) return ended;
      this.breaksAnew = false;
      Object.assign(this, { y, lowest, fitBottom, chainBottom, after, opensSection });
      this.placed.length = placed;
      this.retreats.length = retreats;
      this.room.notes?.reset(notes);
    }
  }

  /**
   * Place a paragraph from a place on, or from its start. Answers the column's end when it ends in
   * there. Beside a float of the page the rest of the paragraph has lines of its own.
   */
  private paragraph(
    block: FlowBlock,
    profile: ParagraphProfile,
    place: FlowPlace | null
  ): Ended | undefined {
    const { lines: clear, rules } = profile;
    // Without floats every page starts at a line of the box.
    const start = !place
      ? 0
      : this.room.floats
        ? lineFrom(clear, place).line
        : lineAt(clear, place);
    const offset = place?.offset ?? clear.offsets[0] ?? 0;
    const opens = offset === (clear.offsets[0] ?? 0) && !place?.skipped;
    const origin = this.y;
    /** Its positioned tables can stay when the paragraph goes. */
    const before = this.room.notes?.mark();
    const partsWith = (y: number, lead: number, parted: boolean): boolean => {
      this.room.notes?.reset(before);
      const extent = lead + (clear.heights[0] ?? 0);
      const place = { y, lead, extent, bottom: this.bottom, parted };
      const { floats } = this.room;
      const cited = floats?.cites(block.id, y, this.region) ?? [];
      const answer = floats?.leaveBehind(block, place, this.region) ?? 'nothing';
      if (answer !== 'nothing') this.admitAll(cited);
      return answer === 'refill';
    };
    if (opens && breaksBefore(block) && !this.pageIsEmpty) {
      const why = partsWith(origin, 0, true) ? 'refill' : 'page-break';
      return { end: token(startOf(block)), why };
    }
    if (lineCount(clear) === 0) return undefined;
    if (opens) this.admitTables(block.id);
    const { bottom } = this;

    let opening = NO_OPENING;
    let carried = 0;
    if (opens) {
      const joins = sharesBorders(paragraphOf(this.above), profile, this.rules);
      const rule = joins ? rules.borders.between : rules.borders.top;
      opening = this.openingOf(block, profile, joins, rule);
    } else if (
      start > 0 &&
      holdsOnlyBreaks(clear, 0, start) &&
      !holdsOnlyBreaks(clear, start, start + 1)
    ) {
      opening = this.openingAfterBreak(block, profile);
    }
    const beside =
      this.room.floats?.beside(
        block,
        {
          offset,
          ...(place?.skipped ? { skipped: place.skipped } : {}),
          opens,
          top: this.y + opening.spaceBefore + opening.ruleRoom,
          spaceBefore: opening.spaceBefore,
          ruleRoom: opening.ruleRoom,
          joined: this.spaceAbove(block),
        },
        this.region
      ) ?? null;
    const lines = beside?.lines ?? clear;
    /** The same for the keep rules. */
    const priced = (rules.keepNext && beside?.priced()) || lines;
    const from = beside ? 0 : start;
    const count = lineCount(lines);
    const placeAt = (line: number): FlowPlace =>
      placeOf(lines, block.id, line, beside ? place : null);

    // A mark that takes no room shows no rules, so the box above it closes on its own.
    const next = this.reader.peekIn(this.region.section, 1);
    const below = collapses(next, block, this.flow, this.rules) ? undefined : paragraphOf(next);
    const closes = !sharesBorders(profile, below, this.rules);
    const closing = closes ? rules.borders.bottom : 0;
    const host = block.room ?? NO_ROOM;
    const padding = this.closingPadding(host, lines.heights[count - 1]!);
    const { notes } = this.room;
    /** This paragraph refers to a footnote of the page. */
    let cites = false;
    const fit = (line: number): number => {
      const isLast = line === count - 1;
      const own = isLast ? closing + padding : 0;
      if (!notes?.cites) return lineFit(lines, line) + own;
      // Above notes the spacing below a line has to fit too, in every mode as its rules say.
      const height = this.obeys('noteAreaHoldsLineSpacing')
        ? lines.heights[line]!
        : lineFit(lines, line);
      const holdsAfter = isLast && (cites || this.obeys('noteAreaHoldsSpaceAfter'));
      return height + own + (holdsAfter ? block.space.after : 0);
    };
    const keepsFirstLine =
      opens &&
      !this.room.floats?.waits &&
      (opensWithBreak(profile, this.rules) || this.loneBreakFits(profile, bottom - this.y));

    let crosses = opens && this.crossesBottom(block, lines.heights[0]!);
    if (opens) {
      const joins = sharesBorders(paragraphOf(this.above), profile, this.rules);
      const rule = joins ? rules.borders.between : rules.borders.top;
      const lead = host.top + this.spaceAbove(block);
      const first = lead + rule + fit(0) - (count === 1 ? padding : 0);
      const top = this.y + lead + rule;
      const skip = beside?.skipBefore(0, top) ?? 0;
      const own = this.withWidget(
        Math.max(
          first,
          beside ? lead + rule + beside.openingExtent(top, count === 1 ? closing : 0) : 0
        ),
        host,
        lead + rule,
        lines
      );
      const need =
        rules.keepNext && !keepsWithNext(this.above)
          ? Math.max(
              own,
              chainNeed(this.chains, {
                ...{ line: 0, lines: priced, y: this.y, rule, bottom },
                lead: lead + (beside?.tableSkip(top) ?? 0),
              })
            )
          : own;
      const mayMove = this.y > 0 && !(this.region.arrivesMoved && this.placed.length === 0);
      const leaves = beside?.leaves(0, top, skip) ?? false;
      if (this.y + need <= bottom) crosses = false;
      if ((this.y + need > bottom || leaves) && mayMove && !keepsFirstLine && !crosses) {
        const kept = this.y + own <= bottom;
        if (kept) this.retreats.push('keep');
        const heads = rules.keepNext && !keepsWithNext(this.above);
        if (partsWith(origin, lead + rule, heads)) return { end: token(placeAt(0)), why: 'refill' };
        return this.movesWhole(placeAt(0), bottom);
      }
      if (keepsFirstLine) opening = NO_OPENING;
    }
    if (!keepsWithNext(this.above)) this.chainBottom = this.atPageTop ? null : bottom;
    carried = this.after;
    let top = this.y;
    let keptBelow: number | undefined;
    this.y += opening.spaceBefore;
    this.y += opening.ruleRoom;
    this.opensSection = false;
    this.after = 0;

    const tail =
      count - chainTailLines(this.chains, { line: from, lines: priced, y: this.y, bottom });
    const alone = this.atPageTop;
    /** A line that is too tall for any page stands on an empty one. */
    const forced = this.pageIsEmpty;
    /** Where each placed line ends. */
    const ends: number[] = [];
    const skips = beside ? new Float64Array(count) : null;
    /** Answers whether these lines have to be placed anew, for a float that they anchor. */
    const put = (to: number): boolean => {
      const isEnd = to === count;
      this.lowest = ends[to - from - 1]!;
      this.fitBottom = this.lowest - (lines.hangs?.[to - 1] ?? 0) + (isEnd ? closing : 0);
      this.placed.push({
        ...opening,
        block: block.id,
        from: placeAt(from),
        to: isEnd ? null : placeAt(to),
        closesWithRule: isEnd && closes && rules.borders.bottom > 0,
        column: this.region.column,
        y: top,
        ...(keptBelow === undefined ? {} : { keptBelow }),
        ...(crosses ? { outOfFlow: true as const } : {}),
        ...(beside ? { beside: { lines, skips, broken: beside.broken, entry: beside.entry } } : {}),
      });
      const { floats } = this.room;
      const answer = floats?.anchor(block, this.placed.at(-1)!, this.lowest, this.region);
      this.breaksAnew = answer === 'again';
      return this.breaksAnew || answer === 'refill';
    };
    const refill: Ended = { end: token(placeAt(from)), why: 'refill' };

    /** The notes of the page before each line, for the lines that a keep rule takes back. */
    const marks: unknown[] = [];
    const breakAt = (line: number, why: Retreat | undefined, limit = this.bottom): Ended => {
      const at = adjustedBreakIndex(line, from, count, rules, alone);
      const reason = why ?? (rules.keepLines && at === from ? 'keep' : 'widow');
      if (why || at < line) this.retreats.push(reason);
      if (at < marks.length + from) notes?.reset(marks[at - from]);
      // Its first line had its place here, so the space above it stays behind.
      if (opens && at === 0) {
        const top = origin + opening.spaceBefore + opening.ruleRoom;
        if (partsWith(top, 0, false)) return { end: token(placeAt(0)), why: 'refill' };
        return this.movesWhole(placeAt(0), limit, block.space.before);
      }
      if (at > from && put(at)) return refill;
      return { end: token(placeAt(at)), why: 'full' };
    };
    for (let line = from; line < count; line += 1) {
      let skip = beside?.skipBefore(line, this.y) ?? 0;
      const over = this.y + (beside?.fitSkip(line, skip) ?? 0) + fit(line) > this.bottom;
      const stays = over && line === 0 && keepsFirstLine;
      if (line === tail) return breakAt(line, 'keep');
      const mayEnd = line > from || !forced || beside?.clearsElsewhere(line, this.y, skip) === true;
      if (over && !stays && !crosses) {
        if (mayEnd) return breakAt(line, undefined);
        // No page has room for the line below its float. Over it, its text can be seen. A line
        // that only holds the anchor stays below, so what follows it starts a new page.
        if (!(lines.flags[line]! & LINE_FLAGS.empty)) {
          this.retreats.push('over');
          skip = 0;
        }
      }
      const leaves = beside?.leaves(line, this.y, skip) ?? false;
      if (leaves && (line > from || !alone)) return breakAt(line, 'anchor');
      if (skips) skips[line] = skip;
      if (line === from) top += skip;
      this.y += skip;
      // A kept break line stands in the page, so that the break itself starts the next one.
      if (stays) {
        keptBelow = this.y;
        top = this.y = Math.min(this.y, Math.max(0, bottom - lines.heights[line]!));
      }
      if (notes) {
        marks.push(notes.mark());
        const references = (beside?.notes ?? profile.notes).filter((note) => note.line === line);
        if (references.length > 0) {
          const bottom = this.y + this.heightHere(lines, line);
          const below = line === count - 1 ? closing + block.space.after : 0;
          const hang = this.obeys('noteAreaHoldsLineSpacing') ? 0 : (lines.hangs?.[line] ?? 0);
          const place = {
            top: this.y,
            bottom: bottom + below,
            fit: bottom - hang + below,
            opening: this.leastBelow({ ...profile, lines }, from, line, bottom),
            blockTop: top,
            movable: line > from || !forced,
            isPair: line === 1 && opens && rules.widowControl && !rules.keepLines && count >= 4,
          };
          if (notes.admit(references, place) === 'move') return breakAt(line, 'notes', this.y);
          cites ||= notes.cites;
        }
      }
      this.y += this.heightHere(lines, line);
      ends.push(this.y);
      // Its float still crosses the end of the page here, so no text follows the line.
      if (leaves) this.y = Math.max(this.y, this.bottom);
      if (breaksAfter(lines, line)) {
        const column = (lines.flags[line]! & LINE_FLAGS.columnBreakAfter) !== 0;
        const why = column ? 'column-break' : 'page-break';
        if (put(line + 1)) return refill;
        if (line + 1 === count) return this.afterBlock(why, closing + block.space.after);
        // The space before waits for the text that the break starts.
        const waits = opens && holdsOnlyBreaks(lines, 0, line + 1) ? carried : 0;
        return { end: token(placeAt(line + 1), waits), why };
      }
    }
    if (put(count)) return refill;
    this.y += closing;
    this.y += block.space.after + host.bottom;
    this.lowest = this.y;
    this.y += host.after;
    this.after = this.rules.spacesAddUp || breaksInText(clear) ? 0 : block.space.after;
    return undefined;
  }

  /** The notes of the positioned tables that stand with `anchor` take their room first. */
  private admitTables(anchor: string): void {
    const { floats, notes } = this.room;
    if (floats && notes) this.admitAll(floats.cites(anchor, this.y, this.region));
  }

  private readonly blockBefore = (): FlowBlock | undefined => this.reader.peek(-1);

  private readonly bottomWith = (cited: readonly RowReference[]): number => {
    const { notes } = this.room;
    if (!notes || cited.length === 0) return this.bottom;
    const mark = notes.mark();
    const refused = cited.find(
      ({ references, place }) => notes.admit(references, { ...place, movable: true }) === 'move'
    );
    const { bottom } = this;
    notes.reset(mark);
    // The table then has to break above the end of that row.
    return refused ? Math.min(bottom, refused.place.bottom - LESS) : bottom;
  };

  private admitAll(cited: readonly RowReference[]): void {
    for (const { references, place } of cited) this.room.notes?.admit(references, place);
  }

  /** What the space before a block adds below the space after the block above. */
  private spaceAbove(block: FlowBlock): number {
    if (dropsSpaceBelowTable(block, this.above, this.flow, this.rules)) return 0;
    return Math.max(block.space.before, this.after) - this.after;
  }

  /** The space and the rule above a paragraph that starts here. */
  private openingOf(
    block: FlowBlock,
    { rules }: ParagraphProfile,
    joins: boolean,
    rule: number
  ): Opening {
    const atTop = this.atPageTop && !this.room.floats?.coversTop(block, this.y, this.region);
    const joined = this.spaceAbove(block);
    // A paragraph keeps its space before at a page top when it opens its section. With a page
    // break of its own it keeps it as the section's first block, or in older modes.
    const keeps =
      this.opensSection ||
      (breaksBefore(block) && (block.opensSection || this.obeys('pageBreakBeforeKeepsSpace')));
    return {
      // The host's room stays where the document's own space drops.
      spaceBefore: (block.room?.top ?? 0) + (atTop && !keeps ? 0 : joined),
      opensWith: rule > 0 ? (joins ? 'between' : 'top') : null,
      ruleRoom: atTop && joins ? rule - rules.borders.betweenGap : rule,
    };
  }

  /** The text after a leading break opens the paragraph, where the break starts it. */
  private openingAfterBreak(block: FlowBlock, { rules }: ParagraphProfile): Opening {
    const keeps = !this.region.opensPage || this.obeys('leadingPageBreakTextKeepsSpaceBefore');
    const { top } = rules.borders;
    return {
      spaceBefore: keeps ? Math.max(block.space.before, this.after) - this.after : 0,
      opensWith: top > 0 ? 'top' : null,
      ruleRoom: top,
    };
  }

  /**
   * The padding of the host that the last line keeps on its page. Padding that no page can hold
   * is cut off, and a widget moves its paragraph as a whole instead.
   */
  private closingPadding({ bottom, after }: HostRoom, lastLine: number): number {
    if (bottom <= 0 || after > 0) return 0;
    return lastLine + bottom <= this.chains.page ? bottom : 0;
  }

  /**
   * What a paragraph needs so that the host's widget stays with it. When both fit an empty page
   * but not the rest of this one, both move on, as the line of an inline picture does.
   */
  private withWidget(
    own: number,
    { bottom, after }: HostRoom,
    opening: number,
    lines: LineProfile
  ): number {
    const reserved = after + bottom;
    if (reserved <= 0 || (after <= 0 && lineCount(lines) > 1)) return own;
    const whole = opening + linesHeight(lines, 0, lineCount(lines)) + reserved;
    return whole <= this.chains.page ? Math.max(own, whole) : own;
  }

  private obeys(rule: Parameters<typeof hasCompatibilityRule>[1]): boolean {
    return hasCompatibilityRule(this.rules.compatibilityMode, rule);
  }

  /** A paragraph of nothing but a page break takes its line where the line has room. */
  private loneBreakFits({ lines, anchors }: ParagraphProfile, room: number): boolean {
    return (
      anchors.length === 0 &&
      lineCount(lines) === 1 &&
      (lines.flags[0]! & LINE_FLAGS.onlyBreak) !== 0 &&
      lines.heights[0]! <= room + SAME_HEIGHT
    );
  }

  /** A line that opens the page can lose some of its height there. */
  private heightHere(lines: LineProfile, line: number): number {
    const height = lines.heights[line]!;
    return this.y === 0 && this.atPageTop ? height - (lines.topTrims?.[line] ?? 0) : height;
  }
}
