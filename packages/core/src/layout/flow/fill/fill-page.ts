// Fills one page from its start token. The regions of the page run the text
// (`columns/regions.ts`), its footnotes take their room from the text (`note-room.ts`), and the
// page gives both their place and says what it has read.
// Its pictures move text in a loop of their own, inside that of the notes (`drawing-room.ts`).

import type {
  BlockCursor,
  FlowBlock,
  PageContent,
  PageEnvironment,
  PageFiller,
  PlacedBox,
  PlacedNotes,
} from '../page-filler.ts';
import type { PageFill } from '../page-entry.ts';
import { TablePaginationError } from '../../table-pagination-error.ts';
import { sameFlowToken, type CarriedFloat, type FlowToken } from '../flow-token.ts';
import { BlockReader } from './block-reader.ts';
import { fillRegions } from './columns/regions.ts';
import { columnFiller } from './fill-column.ts';
import { fillBesideDrawings } from './floats/drawing-room.ts';
import type { FlowRules } from './flow-rules.ts';
import { fillBesideNotes, notesFillPage } from './note-room.ts';
import {
  faultKindOf,
  PageFaultError,
  WaitingNotes,
  type PageFault,
  type PageFaultRemedy,
} from './page-fault.ts';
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

/** Blocks in a row that pages pass over. Beyond that the fault is not that of a block. */
const MAX_PASSED_OVER = 8;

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
    environment: PageEnvironment,
    /** What a page gives up that could not be filled by the rules. */
    remedy?: PageFaultRemedy
  ): PageFill<PageContent> => {
    const { geometry, headerBottom, footerTop, section } = environment;
    const { margin } = geometry;
    const height = Math.max(
      1,
      geometry.height - margin.top - margin.bottom - headerBottom - footerTop
    );
    const edge = geometry.height - margin.top - headerBottom;
    const sheet = { section, bottom: height, edge };
    const pictures =
      remedy === 'text-alone' ? undefined : reader.facts.floats?.(environment, height);
    let floats: PageContent['floats'] = [];
    let owed: readonly CarriedFloat[] = start.floats;
    const fill = (notes: NoteRoom | null) => {
      const text = (room: FloatRoom | null) =>
        fillRegions(run, start, reader, sheet, { notes, floats: room });
      if (!pictures) return text(null);
      const page = fillBesideDrawings(pictures, start.floats, height, notes, text, !!remedy);
      [floats, owed] = [page.placed, page.rest];
      return page.text;
    };
    const measured = reader.facts.footnotes?.(environment, height);
    if (
      measured &&
      !remedy &&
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
    } = !measured
      ? { text: fill(null), placed: null as PlacedNotes | null, rest: start.notes }
      : remedy
        ? withWaitingNotes(new WaitingNotes(measured, start.notes), fill)
        : fillBesideNotes(measured, start.notes, fill);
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
  const fillSettled = (
    start: FlowToken,
    reader: BlockReader,
    environment: PageEnvironment
  ): PageFill<PageContent> => {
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
  /** Blocks passed over since the last page that the rules could fill. */
  let passedOver = 0;
  /** A page that the rules could not fill, by giving up some of them. */
  const fillFaulty = (
    start: FlowToken,
    reader: BlockReader,
    environment: PageEnvironment,
    error: unknown
  ): PageFill<PageContent> => {
    const kind = faultKindOf(error);
    const first = start.at ? blockAt(reader, start.at.block) : undefined;
    const block = first?.box.profile.kind ?? 'carried';
    const tell = (remedy: PageFaultRemedy): void => {
      const fault: PageFault = {
        kind,
        block,
        remedy,
        ...(kind === 'exception' ? { error } : {}),
      };
      if (rules.onFault?.(fault) === false) throw error;
    };
    const nearest = error instanceof PageFaultError ? error.nearest : undefined;
    const from =
      nearest === undefined || !start.at
        ? start
        : { ...start, at: { block: start.at.block, offset: nearest } };
    /** Null when the page cannot be filled that way either. */
    const attempt = (remedy: 'floats-move-nothing' | 'text-alone') => {
      try {
        return fillAround(from, reader, { ...environment, standing: [] }, remedy);
      } catch {
        return null;
      }
    };
    for (const remedy of ['floats-move-nothing', 'text-alone'] as const) {
      const page = attempt(remedy);
      if (!page || sameFlowToken(page.start, page.end)) continue;
      tell(remedy);
      return { ...page, start };
    }
    // The block where the filling broke off, or one that it looked at from there, is at fault.
    // The page ends before it, and the next one starts with it.
    const { place } = reader;
    for (const stop of first ? [place + 1, place] : []) {
      const after = stop > 0 ? reader.stopAt(stop) : undefined;
      const page = after && attempt('text-alone');
      if (!page || page.content.placed.length === 0) continue;
      tell('page-cut-short');
      if (page.end.at) return { ...page, start };
      const opensSection = after.section !== first?.section;
      const at = { block: after.id, offset: offsetOf(after) };
      return { ...page, start, end: { ...page.end, at, opensSection } };
    }
    // When everything fails, such as the measuring of text, an empty document is no way out.
    if ((passedOver += 1) > MAX_PASSED_OVER) throw error;
    tell('block-passed-over');
    const next = first && reader.stopAt(1);
    const end: FlowToken = {
      ...start,
      at: next ? { block: next.id, offset: offsetOf(next) } : null,
      spaceAfter: 0,
      opensSection: next !== undefined && next.section !== first?.section,
      ...(start.at ? {} : { notes: [], floats: [] }),
    };
    return {
      start,
      end,
      environment: environment.key,
      reads: reader.reads,
      height: environment.geometry.height,
      ...environment.place,
      content: { placed: [], regions: [], notes: null, floats: [], retreats: [] },
    };
  };
  return (start, cursor, environment) => {
    if (environment.needsBlank && !start.blankBefore) return blankPage(start, cursor, environment);
    // The page reads its blocks once, also when it is filled again.
    const reader = new BlockReader(cursor);
    if (!rules.onFault) return placing(fillSettled(start, reader, environment));
    try {
      const page = placing(fillSettled(start, reader, environment));
      passedOver = 0;
      return page;
    } catch (error) {
      return fillFaulty(start, reader, environment, error);
    }
  };
};

/** A page that ends where it starts would come again and again. */
function placing(page: PageFill<PageContent>): PageFill<PageContent> {
  if (!sameFlowToken(page.start, page.end)) return page;
  throw new PageFaultError('empty-page', 'A page must place something.');
}

/** The first block of a page, with the reader in front of it. */
function blockAt(reader: BlockReader, block: string): FlowBlock | undefined {
  reader.peek(1);
  reader.goTo(block);
  return reader.peek(1);
}

const offsetOf = ({ box: { profile } }: FlowBlock): number =>
  profile.kind === 'table' ? 0 : (profile.lines.offsets[0] ?? 0);

function withWaitingNotes<Text>(notes: WaitingNotes, fill: (notes: NoteRoom) => Text) {
  const text = fill(notes);
  return { text, ...notes.close() };
}
