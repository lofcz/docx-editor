// Fills one page from its start token. The regions of the page run the text
// (`columns/regions.ts`), its footnotes take their room from the text (`note-room.ts`), and the
// page gives both their place and says what it has read.
// Its pictures move text in a loop of their own, inside that of the notes (`drawing-room.ts`).

import type {
  BlockCursor,
  PageContent,
  PageEnvironment,
  PageFiller,
  PlacedBox,
  PlacedNotes,
} from '../page-filler.ts';
import type { PageFill } from '../page-entry.ts';
import { TablePaginationError } from '../../table-pagination-error.ts';
import type { CarriedFloat, FlowToken } from '../flow-token.ts';
import { BlockReader } from './block-reader.ts';
import { fillRegions } from './columns/regions.ts';
import { columnFiller } from './fill-column.ts';
import { fillBesideDrawings } from './floats/drawing-room.ts';
import type { FlowRules } from './flow-rules.ts';
import { fillBesideNotes, notesFillPage } from './note-room.ts';
import type { FloatRoom, NoteRoom } from './page-parts.ts';
import { tableRules } from './table-rows.ts';

/** The sheet before a section that opens on an odd or an even page. It holds nothing. */
function blankPage(
  start: FlowToken,
  cursor: BlockCursor,
  { key, geometry, place }: PageEnvironment
): PageFill<PageContent> {
  // The blank sheet counts on; only the page after it restarts the number.
  const { restart: _restart, ...read } = place ?? {};
  return {
    start,
    end: { ...start, blankBefore: true },
    environment: key,
    reads: { from: cursor.before?.id ?? null, to: start.at?.block ?? null },
    height: geometry.height,
    ...read,
    content: { placed: [], regions: [], notes: null, floats: [], retreats: [] },
  };
}

/**
 * The page with fewer objects of its header and footer in the way of its text: first without those
 * as tall as the text area, then without any.
 */
function withLessStanding(environment: PageEnvironment, height: number): PageEnvironment {
  const { standing = [] } = environment;
  const lower = standing.filter(
    ({ verticalBand: { y, height: tall } }) => y > 0 || y + tall < height
  );
  return { ...environment, standing: lower.length < standing.length ? lower : [] };
}

/** What `fill` answers, or null when a table row on the page has no room anywhere. */
function whenRowsFit<Page>(fill: () => Page): Page | null {
  try {
    return fill();
  } catch (error) {
    if (error instanceof TablePaginationError) return null;
    throw error;
  }
}

/** Where the first line of a part ends, or where its rows start. */
function endOfFirstLine({ y, spaceBefore, ruleRoom, from, beside }: PlacedBox): number {
  const top = y + spaceBefore + ruleRoom;
  if (!beside) return top;
  const { offsets, heights } = beside.lines;
  return top + (heights[Math.max(0, offsets.indexOf(from.offset))] ?? 0);
}

export const pageFiller: PageFiller<FlowRules> = (rules) => {
  const run = columnFiller(rules, tableRules(rules));
  /** Objects that leave no room for the first line do not move the text of the page. */
  const fillWith = (
    start: FlowToken,
    reader: BlockReader,
    environment: PageEnvironment
  ): PageFill<PageContent> => {
    if (!environment.standing?.length || !start.at) return fillAround(start, reader, environment);
    const page = whenRowsFit(() => fillAround(start, reader, environment));
    const { geometry, headerBottom, footerTop } = environment;
    const { top, bottom } = geometry.margin;
    const height = geometry.height - top - bottom - headerBottom - footerTop;
    if (page) {
      const { placed, floats, notes, retreats } = page.content;
      const opens = placed[0] ? endOfFirstLine(placed[0]) <= height + 0.01 : floats.length || notes;
      // A line over a float had no room beside or below it.
      if (opens && !retreats.includes('over')) return page;
    }
    return fillWith(start, reader, withLessStanding(environment, height));
  };
  const fillAround = (
    start: FlowToken,
    reader: BlockReader,
    environment: PageEnvironment
  ): PageFill<PageContent> => {
    const { geometry, headerBottom, footerTop, section } = environment;
    const { margin } = geometry;
    const height = Math.max(
      1,
      geometry.height - margin.top - margin.bottom - headerBottom - footerTop
    );
    const edge = geometry.height - margin.top - headerBottom;
    const sheet = { section, bottom: height, edge };
    const pictures = reader.facts.floats?.(environment, height);
    let floats: PageContent['floats'] = [];
    let owed: readonly CarriedFloat[] = start.floats;
    const fill = (notes: NoteRoom | null) => {
      const text = (room: FloatRoom | null) =>
        fillRegions(run, start, reader, sheet, { notes, floats: room });
      if (!pictures) return text(null);
      const page = fillBesideDrawings(pictures, start.floats, height, notes, text);
      [floats, owed] = [page.placed, page.rest];
      return page.text;
    };
    const measured = reader.facts.footnotes?.(environment, height);
    if (
      measured &&
      start.at &&
      reader.facts.section(section).waitsForNotes &&
      notesFillPage(measured, start.notes)
    ) {
      const page = fillAround({ ...start, at: null }, reader, environment);
      const { notes, floats } = page.end;
      return {
        ...page,
        start,
        end: { ...start, notes, floats },
        reads: { ...page.reads, to: start.at.block },
      };
    }
    const {
      text,
      placed: notes,
      rest,
    } = measured
      ? fillBesideNotes(measured, start.notes, fill)
      : { text: fill(null), placed: null as PlacedNotes | null, rest: start.notes };
    const { end, placed, regions, retreats } = text;
    // A section that restarts the numbers on a sheet it shares moves those of the later sheets.
    const restarted = regions
      .slice(1)
      .flatMap((region) => reader.facts.section(region.section).restart ?? [])
      .at(-1);
    return {
      start,
      end: rest.length > 0 || owed.length > 0 ? { ...end, notes: rest, floats: owed } : end,
      environment: environment.key,
      reads: reader.reads,
      height: geometry.height,
      ...environment.place,
      ...pictures?.read,
      ...(restarted === undefined ? {} : { continuesAt: restarted + 1 }),
      content: { placed, regions, notes, floats, retreats },
    };
  };
  return (start, cursor, environment) => {
    if (environment.needsBlank && !start.blankBefore) return blankPage(start, cursor, environment);
    // The page reads its blocks once, also when it is filled again.
    const reader = new BlockReader(cursor);
    let page = fillWith(start, reader, environment);
    if (!environment.settle) return page;
    let settled = environment;
    for (let next = environment.settle(page.content.placed); next;) {
      settled = next;
      page = fillWith(start, reader, settled);
      next = settled.settle?.(page.content.placed) ?? null;
    }
    const { geometry, headerBottom, footerTop } = settled;
    const top = geometry.margin.top + headerBottom;
    const height = geometry.height - top - geometry.margin.bottom - footerTop;
    // The page belongs to its place, whatever height its header took there.
    return {
      ...page,
      environment: environment.key,
      content: { ...page.content, area: { top, height } },
    };
  };
};
