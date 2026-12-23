// Fills one page from its start token. The regions of the page run the text
// (`columns/regions.ts`), its footnotes take their room from the text (`note-room.ts`), and the
// page gives both their place and says what it has read.
//
// Without floats so far.

import type {
  BlockCursor,
  PageContent,
  PageEnvironment,
  PageFiller,
  PlacedNotes,
} from '../page-filler.ts';
import type { PageFill } from '../page-entry.ts';
import type { FlowToken } from '../flow-token.ts';
import { BlockReader } from './block-reader.ts';
import { fillRegions } from './columns/regions.ts';
import { columnFiller } from './fill-column.ts';
import type { FlowRules } from './flow-rules.ts';
import { fillBesideNotes } from './note-room.ts';
import type { NoteRoom } from './page-parts.ts';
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
    environment: `blank ${key}`,
    reads: { from: cursor.before?.id ?? null, to: start.at?.block ?? null },
    height: geometry.height,
    ...read,
    content: { placed: [], regions: [], notes: null, floats: [], retreats: [] },
  };
}

export const pageFiller: PageFiller<FlowRules> = (rules) => {
  const run = columnFiller(rules, tableRules(rules));
  return (start, cursor, environment): PageFill<PageContent> => {
    if (environment.needsBlank && !start.blankBefore) return blankPage(start, cursor, environment);
    const { geometry, headerBottom, footerTop, section } = environment;
    const { margin } = geometry;
    const reader = new BlockReader(cursor);
    const height = Math.max(
      1,
      geometry.height - margin.top - margin.bottom - headerBottom - footerTop
    );
    const fill = (notes: NoteRoom | null) =>
      fillRegions(run, start, reader, { section, bottom: height }, { notes, floats: null });
    const measured = cursor.facts.footnotes?.(environment, height);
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
      .map((region) => cursor.facts.section(region.section).restart)
      .findLast((number) => number !== undefined);
    return {
      start,
      end: rest.length > 0 ? { ...end, notes: rest } : end,
      environment: environment.key,
      reads: reader.reads,
      height: geometry.height,
      ...environment.place,
      ...(restarted === undefined ? {} : { continuesAt: restarted + 1 }),
      content: { placed, regions, notes, floats: [], retreats },
    };
  };
};
