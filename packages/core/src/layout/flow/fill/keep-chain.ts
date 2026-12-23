// What a chain of paragraphs that keep with the next one needs (`w:keepNext`, CT_OnOff,
// ECMA-376 Part 1, 17.3.1.15), priced from the profiles ahead.
//
// The chain is read until it is taller than the room and than a whole page. Past that point no
// block can change the answer, so a chain through a whole document costs one page of reads.

import type { LineProfile } from '../../boxes/block-box.ts';
import { hasCompatibilityRule } from '../../compatibility/compatibility-rules.ts';
import { shortestOpeningLines } from '../../pagination-keeps.ts';
import { paragraphOf, type BlockReader } from './block-reader.ts';
import { breaksBefore, sectionMarkOf } from './section-mark.ts';
import type { FlowBlock } from '../page-filler.ts';
import type { FlowRules } from './flow-rules.ts';
import type { TableRules } from './table-parts.ts';
import { breaksAfter, lineCount, linesFit, linesHeight, openingEnd } from './line-runs.ts';

/** Lines on each side of a page break under `w:widowControl` (17.3.1.44). */
const WIDOW_LINES = 2;

/** A chain is read through this many tables whose rows all keep. */
const MAX_TABLES = 8;

/** Lines, and the height from the top of each to the bottom of the floats that it anchors. */
export interface PricedLines extends LineProfile {
  /** At least the height of the line. A float stands beside the lines below, not above them. */
  readonly needs?: Float64Array;
}

/** The story that chains are read in. */
export interface ChainSource {
  readonly reader: BlockReader;
  readonly section: string;
  readonly rules: FlowRules;
  readonly tables: TableRules | null;
  /** The height of a page's text. */
  readonly page: number;
  /**
   * The section has more than one column (`w:cols`, 17.6.4). A chain taller than a column then
   * stays where it is, and no member gives lines for it.
   */
  readonly fitsColumn: boolean;
  /**
   * The lines of a paragraph ahead beside floats, where `left` is the height left above the end of
   * the text. Null when its box says it.
   */
  linesAhead(block: FlowBlock, left: number): PricedLines | null;
  /**
   * How much of the spacing below a last line and of the space after it has to fit above the notes
   * that the page holds. 0 on a page without notes.
   */
  aboveNotes(hang: number, after: number): number;
}

const NO_NOTES = (): number => 0;

/** A text frame is out of the text run, so a chain passes over it. */
const isInFrame = (block: FlowBlock | undefined): boolean => !!paragraphOf(block)?.rules.frame;

function pastFrames({ reader, section }: ChainSource, at: number): number {
  while (isInFrame(reader.peekIn(section, at))) at += 1;
  return at;
}

interface Price {
  /** Up to the shortest opening of the paragraph that the chain is kept with. */
  readonly height: number;
  /** The last member that fits whole in the room and may split, in places ahead, or -1. */
  readonly splits: number;
  readonly endsAtTable?: true;
}

/** The chain that the block at place `first` opens from its line `line` on, in the room left. */
function priced(
  source: ChainSource,
  first: number,
  line: number,
  lead: number,
  room: number,
  tallest: number,
  { tablesRead = 0, linesHere }: { tablesRead?: number; linesHere?: PricedLines } = {}
): Price | null {
  const { reader, section, rules } = source;
  let total = 0;
  let after = 0;
  let splits = -1;
  let fits = true;
  /** The bottom of the lowest float that a line of the chain anchors. */
  let reach = 0;
  const price = (height: number): Price => ({ height: Math.max(height, reach), splits });
  for (let at = first; ; at += 1) {
    const block = reader.peekIn(section, at);
    if (!block) return null;
    if (at > first && isInFrame(block)) continue;
    const { space, box, room: host } = block;
    if (box.profile.kind === 'table') {
      // A table has no space before; the member above keeps its space after.
      const table = at > first ? source.tables?.openingOf(box.profile, source.page) : null;
      if (!table) return null;
      if (table.breaksPage) return price(total - after);
      const through = table.throughHeight;
      const following =
        through === undefined || tablesRead >= MAX_TABLES
          ? undefined
          : openingAfter(source, at + 1, room - total - through, tablesRead + 1);
      const goesOn = typeof following === 'number';
      return {
        ...price(total + (goesOn ? through! + following : table.height)),
        endsAtTable: true,
      };
    }
    const { rules: own } = box.profile;
    // A forced new page drops the space after the paragraph above it.
    if (at > first && breaksBefore(block))
      return price(total - after + source.aboveNotes(0, after));
    if (at === first) total += lead;
    else if (rules.spacesAddUp) total += space.before;
    else total += Math.max(space.before, after) - after;
    // A widget of the host counts below the paragraph that it stands in for.
    const below = host ? host.bottom + host.after : 0;
    if (host && at !== first) total += host.top;
    const lines: PricedLines =
      (at === first ? linesHere : source.linesAhead(block, room - total)) ?? box.profile.lines;
    const from = at === first ? line : 0;
    const end = openingEnd(lines, from);
    const count = lineCount(lines) - from;
    const breaks = end > from && breaksAfter(lines, end - 1);
    const opening = shortestOpeningLines(count, end - from, own);
    const closing = breaks ? 0 : below;
    /** Takes the floats of lines up to `to` into the price. */
    const reachTo = (to: number): void => {
      if (!lines.needs) return;
      let top = total;
      for (let each = from; each < to; each += 1) {
        reach = Math.max(reach, top + lines.needs[each]!);
        top += lines.heights[each]!;
      }
    };
    const fitsTo = (to: number): number => {
      const isEnd = to === from + count;
      const height = linesFit(lines, from, to);
      const hang = linesHeight(lines, from, to) - height;
      return total + height + source.aboveNotes(hang, isEnd ? space.after : 0);
    };
    const shortest = fitsTo(from + opening) + (opening === count ? closing : 0);
    reachTo(from + opening);
    // The last block of a section keeps with nothing, and with no empty mark below it.
    const next = reader.peekIn(section, pastFrames(source, at + 1));
    if (!own.keepNext || !next || sectionMarkOf(next)) return price(shortest);
    const opened = price(shortest);
    reachTo(end);
    const whole = Math.max(fitsTo(end) + closing, reach);
    // A member that may split carries its last line to the page of the next one.
    if (!breaks && opening < count && whole > room) return opened;
    // An authored break holds the opening before it, and ends the chain.
    if (breaks) return price(whole);
    if (whole > room) fits = false;
    else if (fits && opening < count) splits = at;
    total += linesHeight(lines, from, end) + space.after + below;
    after = space.after;
    if (Math.max(total - after, reach) > tallest) return { height: Infinity, splits };
  }
}

/**
 * The height that the block at place `at` needs to open below a table, with its own chain.
 * Undefined after the section's end, 0 when it starts a page, null without a price.
 */
export function openingAfter(
  source: ChainSource,
  at: number,
  room: number,
  tablesRead = MAX_TABLES
): number | null | undefined {
  at = pastFrames(source, at);
  const block = source.reader.peekIn(source.section, at);
  if (!block || sectionMarkOf(block)) return undefined;
  if (breaksBefore(block)) return 0;
  const lead = block.space.before + (block.room?.top ?? 0);
  return priced(source, at, 0, lead, room, Infinity, { tablesRead })?.height ?? null;
}

/** Where the current block stands. */
export interface ChainStart {
  /** The first line that earlier pages do not hold. */
  readonly line: number;
  /** The block's lines beside floats of the page, where they are not those of its box. */
  readonly lines?: PricedLines;
  /** Where the block above ends. */
  readonly y: number;
  /** The space and the host's room above the block, and the room of its opening rule. */
  readonly lead: number;
  readonly rule: number;
  readonly bottom: number;
}

/**
 * The height that the chain of the current block needs from `y` on, or 0 when the block goes by
 * its own fit. A chain that does not fit moves to the next page as a whole. In compatibility
 * mode 15 it stays when a member that fits here may split: that member then gives its last lines
 * to the next page (`chainTailLines`).
 */
export function chainNeed(source: ChainSource, start: ChainStart): number {
  const { y, lead, rule, bottom, line } = start;
  const own = { linesHere: start.lines };
  const room = bottom - y - rule;
  const column = source.page - rule + lead;
  const chain = priced(source, 0, line, lead, room, Math.max(room, column), own);
  if (!chain) return 0;
  const need = chain.height + rule;
  if (y + need <= bottom) return need;
  if (source.fitsColumn) {
    const empty = { ...source, aboveNotes: NO_NOTES };
    const alone = priced(empty, 0, line, lead, column, Math.max(room, column), own);
    if (!alone) return 0;
    if (alone.height > column) return alone.endsAtTable ? need : 0;
  }
  const { compatibilityMode } = source.rules;
  const givesLines = hasCompatibilityRule(compatibilityMode, 'keepNextGivesTailLines');
  return givesLines && chain.splits >= 0 ? 0 : need;
}

/**
 * Compatibility mode 15: the lines that the current block gives to the next page although they
 * fit here, so that the chain after it holds. 0 when it keeps them.
 */
export function chainTailLines(
  source: ChainSource,
  { line, lines, y, bottom }: Pick<ChainStart, 'line' | 'lines' | 'y' | 'bottom'>
): number {
  if (!hasCompatibilityRule(source.rules.compatibilityMode, 'keepNextGivesTailLines')) return 0;
  const { keepNext, widowControl } = paragraphOf(source.reader.peek(0))!.rules;
  if (!keepNext) return 0;
  const room = bottom - y;
  const own = { linesHere: lines };
  const chain = priced(source, 0, line, 0, room, Math.max(room, source.page), own);
  if (!chain || chain.height <= room || chain.splits !== 0) return 0;
  if (source.fitsColumn) {
    const empty = { ...source, aboveNotes: NO_NOTES };
    const alone = priced(empty, 0, line, 0, source.page, Math.max(room, source.page), own);
    if (!alone || alone.height > source.page) return 0;
  }
  return widowControl ? WIDOW_LINES : 1;
}
