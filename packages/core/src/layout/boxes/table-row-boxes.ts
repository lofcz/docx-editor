// The rows of a table apart from any page.
//
// A whole row looks the same wherever it stands. So it is laid out once, at the top of nothing,
// and every place moves that copy. A page that is filled again, below an edit or after an edit in
// another row, lays out no row that it has seen. Every page places its rows this way, also the
// first time, so a row never tells how its page was reached.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { DRAWING, paragraphContentFlags } from '../../store/package/paragraph-content-flags.ts';
import { sharedCellContentInsets } from '../cell-content-insets-memo.ts';
import { breakCacheOver } from '../paragraph-cache-peek.ts';
import type {
  BlockFragmentRecord,
  LineRecord,
  TableCellFragmentRecord,
  TableRowFragmentRecord,
} from '../semantic-records.ts';
import { layoutRowFragment, type TableFlowDeps } from '../semantic-table-layout.ts';
import type { SemanticTableRow } from '../semantic-table.ts';
import { shiftBlocks } from '../table-fragment-finalize.ts';
import { sameTableRow } from '../table-row-changes.ts';
import { withLines } from '../table-row-geometry-reuse.ts';
import type { RowStartProbe } from '../table-row-probe-reuse.ts';

export type PlacedRow = ReturnType<typeof layoutRowFragment>;

/** Column widths, the left edge of the table and the spacing between its cells. */
export interface RowGrid {
  readonly cols: readonly number[];
  readonly left: number;
  readonly cellSpacingPt: number;
}

interface RowBox extends RowGrid {
  readonly row: SemanticTableRow;
  /** A copy of a header row on a later page. */
  readonly asRepeat: boolean;
  /** What the place of the row in its part of the table changes: the rules that it closes with. */
  readonly own: readonly (readonly [string, unknown])[];
  /** The names in the break cache of the lines in its cells. */
  readonly breakKeys: readonly string[];
  /** The row at 0, and where it was placed last. */
  readonly at0: PlacedRow;
  placed: PlacedRow;
  /** What the row answered at the ends of pages. */
  starts?: RowStarts;
}

/**
 * The rooms in which a row could start and those in which it could not. More room never takes a
 * start away, so one room of each kind answers for all beyond it.
 */
interface RowStarts {
  /** The lines of its paragraphs, which only the first question breaks. */
  readonly breaks: TableFlowDeps['cache'];
  /** By whether the row opens its page. */
  readonly rooms: Map<boolean | undefined, { least: number; tooSmall: number }>;
}

/** Ways in which one row can stand: first, last, between others, below a repeat, as a repeat. */
const WAYS = 5;

/** Whether a whole row holds text alone: a table in a cell looks at the page. */
export function holdsText(row: SemanticTableRow): boolean {
  let known = textRows.get(row);
  if (known === undefined) {
    const text = ({ kind }: OoxmlElement): boolean => kind === 'paragraph';
    textRows.set(row, (known = row.cells.every(({ blocks }) => blocks.every(text))));
  }
  return known;
}
const textRows = new WeakMap<SemanticTableRow, boolean>();

/**
 * Whether a merge with turned text starts in the row. Its lines are as long as the rows below it
 * on the page are high together, so the row alone does not tell how it looks.
 */
const turnsWithRowsBelow = ({ cells }: SemanticTableRow): boolean =>
  cells.some(
    ({ textDirection, headsVerticalMerge, restartsVerticalMerge }) =>
      textDirection !== 'horizontal' && (headsVerticalMerge || restartsVerticalMerge)
  );

/** Equal plain data, with maps by their entries. */
function same(left: unknown, right: unknown): boolean {
  if (Object.is(left, right)) return true;
  if (left instanceof Map && right instanceof Map)
    return (
      left.size === right.size &&
      [...left].every(([key, value]) => right.has(key) && same(value, right.get(key)))
    );
  if (typeof left !== 'object' || typeof right !== 'object' || !left || !right) return false;
  const [mine, other] = [Object.entries(left), right as Readonly<Record<string, unknown>>];
  return (
    mine.length === Object.keys(right).length &&
    mine.every(([key, value]) => key in other && same(value, other[key]))
  );
}

/** A row that asks its page for nothing but height: no picture, and no text along the height. */
const asksHeightAlone = ({ cells }: SemanticTableRow): boolean =>
  cells.every(
    ({ textDirection, blocks }) =>
      textDirection === 'horizontal' &&
      !blocks.some((block) => paragraphContentFlags(block) & DRAWING)
  );

let laidOut: { rows: number } | null = null;

/** @internal Counts the whole rows that are laid out, for tests that must see them kept. */
export function rowBoxesTestRecorder(): { readonly rows: number; dispose(): void } {
  const counts = { rows: 0 };
  laidOut = counts;
  return {
    get rows() {
      return counts.rows;
    },
    dispose() {
      if (laidOut === counts) laidOut = null;
    },
  };
}

export class TableRowBoxes {
  private readonly boxes = new Map<string, RowBox[]>();
  /** The names of the lines of the row that is laid out now. */
  private heard: string[] | null = null;

  /** Lines with this name go into a cell. Only those of a whole row are remembered. */
  hear(breakKey: string): void {
    this.heard?.push(breakKey);
  }

  /** The names of the lines in all kept rows. */
  *breakKeys(): Iterable<string> {
    for (const ways of this.boxes.values()) for (const box of ways) yield* box.breakKeys;
  }

  /** The height of the whole row, or null for a row that has no box. */
  heightOf(row: SemanticTableRow, grid: RowGrid, deps: TableFlowDeps, base: TableFlowDeps) {
    return this.boxOf(row, grid, deps, base)?.at0.record.box.height ?? null;
  }

  /** Whether every cell can start in `room`. A place at the end of a page asks this again and again. */
  startsIn(
    row: SemanticTableRow,
    grid: RowGrid,
    room: number,
    deps: TableFlowDeps,
    base: TableFlowDeps,
    probe: RowStartProbe
  ): boolean {
    const box = asksHeightAlone(row) ? this.boxOf(row, grid, deps, base) : null;
    if (!box) return probe();
    box.starts ??= { breaks: deps.cache && breakCacheOver(deps.cache), rooms: new Map() };
    const { breaks, rooms } = box.starts;
    let known = rooms.get(deps.rowAtPageStart);
    if (!known) rooms.set(deps.rowAtPageStart, (known = { least: Infinity, tooSmall: -Infinity }));
    if (room >= known.least) return true;
    if (room <= known.tooSmall) return false;
    const starts = probe(breaks);
    known[starts ? 'least' : 'tooSmall'] = room;
    return starts;
  }

  /** The whole row with its top at `top`. `base` is what all rows of the table are placed with. */
  place(
    row: SemanticTableRow,
    grid: RowGrid,
    top: number,
    deps: TableFlowDeps,
    base: TableFlowDeps,
    asRepeat = false
  ): PlacedRow | null {
    const box = this.boxOf(row, grid, deps, base, asRepeat);
    if (!box) return null;
    if (box.placed.record.box.y !== top) box.placed = movedTo(box.at0, top);
    const occurrence = asRepeat ? deps.pageOccurrenceKey?.() : undefined;
    if (occurrence === undefined) return box.placed;
    // The lines of a copy have names of their own on every page.
    return { ...box.placed, record: restamped(box.placed.record, deps, occurrence) };
  }

  /**
   * The boxes of all rows but `others`, for a table in which these show something else. An undo goes
   * back to the table before, so its boxes stay as they are.
   */
  without(others: Iterable<string>): TableRowBoxes {
    const boxes = new TableRowBoxes();
    for (const [id, ways] of this.boxes) boxes.boxes.set(id, [...ways]);
    for (const id of others) boxes.boxes.delete(id);
    return boxes;
  }

  /** Forgets the rows that the table no longer has. */
  keepOnly(rows: ReadonlySet<string>): void {
    for (const id of this.boxes.keys()) if (!rows.has(id)) this.boxes.delete(id);
  }

  private boxOf(
    row: SemanticTableRow,
    grid: RowGrid,
    deps: TableFlowDeps,
    base: TableFlowDeps,
    asRepeat = false
  ): RowBox | null {
    if (deps.pageExclusionZones?.().length || !holdsText(row) || turnsWithRowsBelow(row))
      return null;
    const own = ownInputs(row, deps, base, grid.cellSpacingPt === 0);
    const ways = this.boxes.get(row.id) ?? [];
    const known = ways.find(
      (box) =>
        box.asRepeat === asRepeat &&
        box.left === grid.left &&
        box.cellSpacingPt === grid.cellSpacingPt &&
        same(box.cols, grid.cols) &&
        same(box.own, own) &&
        (box.row === row || sameTableRow(box.row, row))
    );
    if (known) return known;
    const { cols, left, cellSpacingPt } = grid;
    if (laidOut) laidOut.rows += 1;
    const breakKeys: string[] = (this.heard = []);
    const at0 = layoutRowFragment(row, cols, left, 0, asRepeat, 0, deps, cellSpacingPt);
    this.heard = null;
    if (at0.remainder) return null;
    const box: RowBox = { ...grid, row, asRepeat, own, breakKeys, at0, placed: at0 };
    // Another way of the same row stays; the same way of a row that changed goes.
    const others = ways.filter((way) => sameTableRow(way.row, row)).slice(1 - WAYS);
    this.boxes.set(row.id, [...others, box]);
    return box;
  }
}

/**
 * The inputs of a row that differ from those of its table, and the insets its cells get. Whether
 * the row opens its page matters only to a row that a page cuts, so it does not count.
 */
function ownInputs(
  row: SemanticTableRow,
  deps: TableFlowDeps,
  base: TableFlowDeps,
  collapsedBorders: boolean
): readonly [string, unknown][] {
  const { cellContentInsets, cellMinimumContentInsets, rowAtPageStart: _, ...others } = deps;
  const insets = row.cells.map((cell) => [
    cellContentInsets?.get(cell.id) ?? sharedCellContentInsets(cell, collapsedBorders),
    cellMinimumContentInsets?.get(cell.id) ?? cell.minimumContentInsets,
  ]);
  const changed = Object.entries(others).filter(
    ([key, value]) => value !== base[key as keyof TableFlowDeps]
  );
  return [['insets', insets], ...changed];
}

/** A row that was laid out at 0, with its top at `top`. */
export function movedTo<Row extends Pick<PlacedRow, 'record' | 'bottom'>>(
  row: Row,
  top: number
): Row {
  const { record } = row;
  const moved: TableRowFragmentRecord = {
    ...record,
    box: { ...record.box, y: record.box.y + top },
    cells: record.cells.map((cell) => ({
      ...cell,
      box: { ...cell.box, y: cell.box.y + top },
      blocks: shiftBlocks(cell.blocks, top),
    })),
  };
  return { ...row, record: moved, bottom: row.bottom + top };
}

/**
 * `record` with each line's id made by `deps.nextLineId` for this occurrence, in placement
 * order: cells, then blocks, then lines, as row placement assigns them.
 */
function restamped(
  record: TableRowFragmentRecord,
  deps: TableFlowDeps,
  occurrence: string
): TableRowFragmentRecord {
  const cells: TableCellFragmentRecord[] = [];
  for (const cell of record.cells) {
    const blocks: BlockFragmentRecord[] = [];
    for (const block of cell.blocks) {
      if (block.kind !== 'paragraph') throw new Error('A kept header row holds only paragraphs');
      const lines: LineRecord[] = [];
      for (let index = 0; index < block.lines.length; index += 1) {
        const line = block.lines[index]!;
        lines.push({
          ...line,
          id: deps.nextLineId(line.range.paragraphId, line.range.start, index, occurrence),
        });
      }
      blocks.push(withLines(block, lines));
    }
    cells.push({ ...cell, blocks });
  }
  return { ...record, cells };
}
