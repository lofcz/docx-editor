// Where the text of a table stands on a page that holds a part of the table.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { lineSegments } from '../line-segments.ts';
import { paragraphFragmentsOfBlocks } from '../semantic-record-queries.ts';
import type { TableFragmentRecord } from '../semantic-records.ts';
import type { FlowPlace } from './flow-token.ts';

/** Text in the offsets of its paragraph. */
export interface ParagraphText {
  readonly paragraphId: string;
  readonly start: number;
  readonly end: number;
}

type Range = readonly [start: number, end: number];
const rangesOf = new WeakMap<TableFragmentRecord, ReadonlyMap<string, Range>>();

/** What the rows show of each paragraph. A repeated heading row shows its text again, not anew. */
function rangesIn(rows: TableFragmentRecord): ReadonlyMap<string, Range> {
  const known = rangesOf.get(rows);
  if (known) return known;
  const ranges = new Map<string, Range>();
  for (const { paragraphId, lines } of paragraphFragmentsOfBlocks([rows])) {
    if (lines.length === 0) ranges.set(paragraphId, [0, 0]);
    for (const { paragraphId: own, start, end } of lines.flatMap(lineSegments)) {
      const [from, to] = ranges.get(own) ?? [start, end];
      ranges.set(own, [Math.min(from, start), Math.max(to, end)]);
    }
  }
  rangesOf.set(rows, ranges);
  return ranges;
}

/** Whether the rows show any of the text, or the paragraph of a text that is empty. */
export function tableShows(rows: TableFragmentRecord, text: ParagraphText): boolean {
  const range = rangesIn(rows).get(text.paragraphId);
  return !!range && (text.start === text.end || (text.end > range[0] && text.start < range[1]));
}

/** The first and the last place of what an element of the table holds, in the order of the file. */
type Extents = ReadonlyMap<string, Range>;
const extentsOf = new WeakMap<OoxmlElement, Extents>();

function extentsIn(table: OoxmlElement): Extents {
  const known = extentsOf.get(table);
  if (known) return known;
  const extents = new Map<string, Range>();
  let next = 0;
  const visit = (node: OoxmlElement): void => {
    const first = (next += 1);
    if (node.kind !== 'paragraph')
      for (const child of node.children) if (child.kind !== 'textValue') visit(child);
    extents.set(node.id, [first, next]);
  };
  visit(table);
  extentsOf.set(table, extents);
  return extents;
}

/** Whether the pages before `from` hold all of the text, for a text that the page does not show. */
export function tableHeldBefore(
  table: OoxmlElement,
  from: FlowPlace,
  { paragraphId, end }: ParagraphText
): boolean {
  const extents = extentsIn(table);
  const [at] = extents.get(paragraphId) ?? [0];
  /** Where the text stands beside an element: before it (-1), in it (0) or after it (1). */
  const beside = (id: string): number => {
    const [first, last] = extents.get(id) ?? [0, 0];
    return at < first ? -1 : at > last ? 1 : 0;
  };
  const heldBefore = (place: FlowPlace | null): boolean => {
    if (!place) return true;
    const side = beside(place.block);
    if (side !== 0) return side < 0;
    if (!place.row) return place.offset > 0 && end <= place.offset;
    const row = beside(place.row.row);
    if (row !== 0) return row < 0;
    const cell = place.row.cells.find((own) => beside(own.cell) === 0);
    return !!cell && heldBefore(cell.at);
  };
  return heldBefore(from);
}
