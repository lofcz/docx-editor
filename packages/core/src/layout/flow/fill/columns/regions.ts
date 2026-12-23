// Puts the text of one page into regions: the columns of its section, and below them the columns
// of the sections that go on on the same sheet (`w:type` continuous, CT_SectType, ECMA-376
// Part 1, 17.6.22).
//
// The page is filled forward, region by region. Only a section whose columns balance is filled
// more than once, and that search stays inside its region (`balance.ts`).

import type { FlowToken } from '../../flow-token.ts';
import type {
  FlowBlock,
  PageContent,
  PageRegion,
  PlacedBox,
  SectionFlow,
} from '../../page-filler.ts';
import type { BlockReader } from '../block-reader.ts';
import type { ColumnFill, ColumnRegion, PageRoom } from '../page-parts.ts';
import { sectionMarkOf } from '../section-mark.ts';
import { balancedColumns } from './balance.ts';

/** The text run of the document, over the reader of the page. */
export type RunColumn = (
  start: FlowToken,
  reader: BlockReader,
  region: ColumnRegion,
  room: PageRoom
) => ColumnFill;

/** The sheet that the regions stand on. */
export interface Sheet {
  readonly section: string;
  /** Height of the text area. */
  readonly bottom: number;
  /** The lower edge of the sheet, from the top of the text area. */
  readonly edge?: number;
}

/** The columns of one section on one page. */
export interface ColumnsFill {
  readonly end: FlowToken;
  readonly why: ColumnFill['why'];
  readonly placed: readonly PlacedBox[];
  readonly retreats: PageContent['retreats'];
  /** Below the last part of each column that holds text. */
  readonly bottoms: readonly number[];
}

/** Runs text through all columns of a region that ends at `bottom`. */
export type RunColumns = (bottom: number) => ColumnsFill;

export type RegionsFill = Pick<PageContent, 'placed' | 'regions' | 'retreats'> &
  Pick<ColumnFill, 'end' | 'why'>;

const lowest = (top: number, bottoms: readonly number[]): number =>
  bottoms.reduce((low, bottom) => Math.max(low, bottom), top);

export function fillRegions(
  run: RunColumn,
  start: FlowToken,
  reader: BlockReader,
  sheet: Sheet,
  room: PageRoom
): RegionsFill {
  const placed: PlacedBox[] = [];
  const regions: PageRegion[] = [];
  const retreats: PageContent['retreats'][number][] = [];
  reader.peek(1);
  const hostLeft = reader.facts.section(sheet.section).left;
  let { section } = sheet;
  let top = 0;
  let from = start;
  for (;;) {
    const flow = reader.facts.section(section);
    const columns = flow.columns.map(({ x, width }) => ({ x: x + flow.left - hostLeft, width }));
    const place = { section, columns, top };
    const edge = sheet.edge ?? sheet.bottom;
    const runColumns: RunColumns = (bottom) =>
      fillColumns(run, from, reader, { ...place, bottom, edge }, room);
    // A section that holds nothing but its mark has no text to balance.
    const fill =
      flow.balances && !isMarkAlone(reader.peek(1))
        ? balancedColumns(runColumns, {
            top,
            bottom: sheet.bottom,
            columns: columns.length,
            room,
            reader,
          })
        : runColumns(sheet.bottom);
    // A section that found no room below the others starts on the next page.
    if (regions.length > 0 && fill.placed.length === 0 && samePlace(fill.end, from))
      return { end: fill.end, why: fill.why, placed, regions, retreats };
    const bottom = lowest(top, fill.bottoms);
    regions.push({ ...place, first: placed.length, bottom, separator: flow.separator });
    placed.push(...fill.placed);
    retreats.push(...fill.retreats);
    const { end, why } = fill;
    const next = why === 'section' ? sectionOf(reader, end) : undefined;
    if (next === undefined || !reader.facts.section(next).sharesSheet)
      return { end, why, placed, regions, retreats };
    // Only a section with nothing above it on the sheet opens the way it does on a new one.
    from = { ...end, opensSection: bottom === 0 };
    section = next;
    top = Math.max(bottom, room.floats?.capsBottom ?? 0);
  }
}

const samePlace = ({ at: left }: FlowToken, { at: right }: FlowToken): boolean =>
  left?.block === right?.block && left?.offset === right?.offset;

const isMarkAlone = (block: FlowBlock | undefined): boolean =>
  block?.opensSection === true && sectionMarkOf(block) !== null;

/** The section that the flow goes on in, and the reader at its first block. */
function sectionOf(reader: BlockReader, { at }: FlowToken): string | undefined {
  if (!at) return undefined;
  reader.goTo(at.block);
  return reader.peek(1)?.section;
}

function fillColumns(
  run: RunColumn,
  start: FlowToken,
  reader: BlockReader,
  place: Pick<PageRegion, 'section' | 'columns' | 'top' | 'bottom'> &
    Pick<SectionFlow, 'columns'> &
    Pick<ColumnRegion, 'edge'>,
  room: PageRoom
): ColumnsFill {
  const { section, columns, top, bottom, edge } = place;
  const placed: PlacedBox[] = [];
  const retreats: PageContent['retreats'][number][] = [];
  const bottoms: number[] = [];
  let from = start;
  let arrivesMoved = false;
  for (let column = 0; ; column += 1) {
    if (from.at) reader.goTo(from.at.block);
    const region = {
      section,
      column,
      ...columns[column]!,
      top,
      bottom,
      edge,
      opensPage: top === 0,
      arrivesMoved,
    };
    const fill = run(from, reader, region, room);
    placed.push(...fill.placed);
    retreats.push(...fill.retreats);
    bottoms.push(fill.bottom);
    const goesOn = fill.why === 'full' || fill.why === 'column-break';
    if (!goesOn || fill.end.at === null || column + 1 === columns.length)
      return { end: fill.end, why: fill.why, placed, retreats, bottoms };
    from = fill.end;
    arrivesMoved = fill.why === 'full';
  }
}
