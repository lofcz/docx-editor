// Runs text down one column: the blocks in order, up to the first line that does not fit, moved
// back where a keep rule wants it.
//
// The run goes forward once and never places a block again. A rule that needs to know what comes
// looks ahead, at most as far as a page is high. So the result follows from the token, the
// blocks and the region, and the work from the column.

import { adjustedBreakIndex } from '../../pagination-keeps.ts';
import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import { LINE_FLAGS, type LineProfile, type ParagraphProfile } from '../../boxes/block-box.ts';
import type { TableProfile } from '../../boxes/block-box.ts';
import type { FlowPlace, FlowToken } from '../flow-token.ts';
import type { FlowBlock, PageContent, PlacedBox } from '../page-filler.ts';
import { keepsWithNext, paragraphOf, type BlockReader } from './block-reader.ts';
import { chainNeed, chainTailLines, openingAfter, type ChainSource } from './keep-chain.ts';
import type { FlowRules } from './flow-rules.ts';
import {
  breaksAfter,
  holdsOnlyBreaks,
  lineAt,
  lineCount,
  lineFit,
  linesHeight,
  opensWithBreak,
  sharesBorders,
} from './line-runs.ts';
import type { ColumnFill, ColumnRegion, PageRoom } from './page-parts.ts';
import type { TableRules } from './table-parts.ts';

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

class ColumnRun {
  private readonly placed: PlacedBox[] = [];
  private readonly retreats: Retreat[] = [];
  private readonly chains: ChainSource;
  private y: number;
  /** Space after the last block that still joins the space before the next one. */
  private after = 0;
  private opensSection = false;
  private above: FlowBlock | undefined;

  constructor(
    private readonly rules: FlowRules,
    private readonly tables: TableRules | null,
    private readonly reader: BlockReader,
    private readonly region: ColumnRegion,
    private readonly room: PageRoom
  ) {
    this.y = region.top;
    const { section, bottom, top } = region;
    this.chains = {
      reader,
      section,
      rules,
      tables,
      page: region.opensPage ? bottom - top : bottom,
    };
  }

  run(start: FlowToken): ColumnFill {
    this.after = start.spaceAfter;
    this.opensSection = start.opensSection;
    this.above = this.reader.before;
    const ended: Ended = start.at ? this.blocks(start.at) : { end: token(null), why: 'story' };
    const { placed, retreats, y } = this;
    return { ...ended, placed, retreats, bottom: y };
  }

  /** Where text has to end now: above the notes of the page. */
  private get bottom(): number {
    return Math.min(this.region.bottom, this.room.notes?.bottom ?? Infinity);
  }

  /** Nothing stands above on the page, in this region or over it. */
  private get atPageTop(): boolean {
    return this.region.opensPage && this.placed.length === 0;
  }

  private blocks(first: FlowPlace): Ended {
    let from: FlowPlace | null = first;
    for (;;) {
      const block = this.reader.peek(1);
      if (!block) return { end: token(null, this.after), why: 'story' };
      if (block.section !== this.region.section)
        return { end: token(startOf(block), this.after, true), why: 'section' };
      this.reader.next();
      if (!from && this.room.floats?.takes(block, this.y, this.region)) continue;
      const { profile } = block.box;
      const ended: Ended | undefined =
        profile.kind === 'table'
          ? this.table(block, profile, from)
          : this.paragraph(block, profile, from ? lineAt(profile.lines, from) : 0);
      if (ended) return ended;
      from = null;
      this.above = block;
    }
  }

  /** The column ends below the current block. */
  private afterBlock(why: ColumnFill['why']): Ended {
    const block = this.reader.peek(1);
    if (!block) return { end: token(null), why };
    return { end: token(startOf(block), 0, block.section !== this.region.section), why };
  }

  private table(
    block: FlowBlock,
    profile: TableProfile,
    from: FlowPlace | null
  ): Ended | undefined {
    if (!this.tables) throw new Error('The filler was made without table rules');
    const table = this.tables.fill(block, profile, from?.row ? from : null, {
      y: this.y,
      bottom: this.bottom,
      pageHoldsContent: !this.atPageTop,
      spaceAfter: this.after,
      following: (room) => openingAfter(this.chains, 1, room),
    });
    if (table.moved) this.retreats.push('keep');
    if (table.part)
      this.placed.push({
        ...table.part,
        block: block.id,
        column: this.region.column,
        y: this.y,
      });
    this.y = table.y;
    this.after = 0;
    this.opensSection = false;
    if (table.end) return { end: token(table.end), why: 'full' };
    return table.endsPage ? this.afterBlock('full') : undefined;
  }

  /** Place a paragraph from line `from` on. Answers the column's end when it ends in there. */
  private paragraph(block: FlowBlock, profile: ParagraphProfile, from: number): Ended | undefined {
    const { lines, rules } = profile;
    const { bottom } = this;
    const count = lineCount(lines);
    const placeAt = (line: number): FlowPlace => ({
      block: block.id,
      offset: lines.offsets[line]!,
    });
    if (from === 0 && rules.breakBefore && !this.atPageTop)
      return { end: token(placeAt(0)), why: 'page-break' };
    if (count === 0) return undefined;

    const below = paragraphOf(this.reader.peekIn(this.region.section, 1));
    const closes = !sharesBorders(profile, below, this.rules);
    const closing = closes ? rules.borders.bottom : 0;
    const host = block.room ?? NO_ROOM;
    const padding = this.closingPadding(host, lines.heights[count - 1]!);
    const fit = (line: number): number =>
      lineFit(lines, line) + (line === count - 1 ? closing + padding : 0);
    const keepsFirstLine =
      from === 0 &&
      (opensWithBreak(profile, this.rules) || this.loneBreakFits(profile, bottom - this.y));

    let opening = NO_OPENING;
    if (from === 0) {
      const joins = sharesBorders(paragraphOf(this.above), profile, this.rules);
      const rule = joins ? rules.borders.between : rules.borders.top;
      const lead = host.top + Math.max(block.space.before, this.after) - this.after;
      const first = lead + rule + lineFit(lines, 0) + (count === 1 ? closing : 0);
      const own = this.withWidget(first, host, lead + rule, lines);
      const need =
        rules.keepNext && !keepsWithNext(this.above)
          ? Math.max(own, chainNeed(this.chains, { line: 0, y: this.y, lead, rule, bottom }))
          : own;
      if (this.y + need > bottom && this.y > 0 && !keepsFirstLine) {
        if (this.y + own <= bottom) this.retreats.push('keep');
        return { end: token(placeAt(0)), why: 'full' };
      }
      if (!keepsFirstLine) opening = this.openingOf(block, profile, joins, rule);
    } else if (holdsOnlyBreaks(lines, 0, from) && !holdsOnlyBreaks(lines, from, from + 1)) {
      opening = this.openingAfterBreak(block, profile);
    }
    const carried = this.after;
    let top = this.y;
    let keptBelow: number | undefined;
    this.y += opening.spaceBefore;
    this.y += opening.ruleRoom;
    this.opensSection = false;
    this.after = 0;

    const tail = count - chainTailLines(this.chains, { line: from, y: this.y, bottom });
    const alone = this.atPageTop;
    const place = (to: number): void => {
      const ends = to === count;
      this.placed.push({
        ...opening,
        block: block.id,
        from: placeAt(from),
        to: ends ? null : placeAt(to),
        closesWithRule: ends && closes && rules.borders.bottom > 0,
        column: this.region.column,
        y: top,
        ...(keptBelow === undefined ? {} : { keptBelow }),
      });
    };

    const { notes } = this.room;
    /** The notes of the page before each line, for the lines that a keep rule takes back. */
    const marks: unknown[] = [];
    const breakAt = (line: number, why: Retreat | undefined): Ended => {
      const at = adjustedBreakIndex(line, from, count, rules, alone);
      const reason = why ?? (rules.keepLines && at === from ? 'keep' : 'widow');
      if (why || at < line) this.retreats.push(reason);
      if (at < marks.length + from) notes?.reset(marks[at - from]);
      if (at > from) place(at);
      return { end: token(placeAt(at)), why: 'full' };
    };
    for (let line = from; line < count; line += 1) {
      const over = this.y + fit(line) > this.bottom;
      const stays = over && line === 0 && keepsFirstLine;
      if (line === tail) return breakAt(line, 'keep');
      if (over && !stays && (line > from || !alone)) return breakAt(line, undefined);
      // A kept break line stands in the page, so that the break itself starts the next one.
      if (stays) {
        keptBelow = this.y;
        top = this.y = Math.min(this.y, Math.max(0, bottom - lines.heights[line]!));
      }
      if (notes) {
        marks.push(notes.mark());
        const references = profile.notes.filter((note) => note.line === line);
        const place = { top: this.y, bottom: this.y + fit(line), blockTop: top };
        const moves = references.length > 0 && notes.admit(references, place) === 'move';
        if (moves && (line > from || !alone)) return breakAt(line, 'notes');
      }
      this.y += this.heightHere(lines, line);
      if (breaksAfter(lines, line)) {
        const column = (lines.flags[line]! & LINE_FLAGS.columnBreakAfter) !== 0;
        const why = column ? 'column-break' : 'page-break';
        place(line + 1);
        if (line + 1 === count) return this.afterBlock(why);
        // The space before waits for the text that the break starts.
        const waits = holdsOnlyBreaks(lines, 0, line + 1) ? carried : 0;
        return { end: token(placeAt(line + 1), waits), why };
      }
    }
    place(count);
    this.y += closing;
    this.y += block.space.after + host.bottom;
    this.y += host.after;
    this.after = this.rules.spacesAddUp || breaksInText(lines) ? 0 : block.space.after;
    return undefined;
  }

  /** The space and the rule above a paragraph that starts here. */
  private openingOf(
    block: FlowBlock,
    { rules }: ParagraphProfile,
    joins: boolean,
    rule: number
  ): Opening {
    const atTop = this.atPageTop;
    const joined = Math.max(block.space.before, this.after) - this.after;
    // A paragraph keeps its space before at a page top when it opens its section. With a page
    // break of its own it keeps it as the section's first block, or in older modes.
    const keeps =
      this.opensSection ||
      (rules.breakBefore && (block.opensSection || this.obeys('pageBreakBeforeKeepsSpace')));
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