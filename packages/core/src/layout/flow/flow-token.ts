// Where a page starts, and everything the flow carries over the page line.
//
// A page is a pure result of its start token, the blocks it reads and its environment. So the
// token must hold every input that comes from earlier pages. A value that a page needs and
// that is neither here, nor in a block box, nor in the environment is a defect of the filler:
// the page would then depend on how it was reached.

import type { ExclusionZone } from '../drawing-exclusion.ts';
import type { AnchoredDrawingRecord } from '../drawing-layout.ts';
import type { HeaderGroupStart } from '../table-header-group-start.ts';

/** What earlier pages decided for a table and a later page cannot read from its rows. */
export interface TableCarry {
  /** Header rows repeat at the top of the pages that follow, and this page offers it. */
  readonly repeats: boolean;
  readonly repeat: boolean;
  /** No row stands on an earlier page: the table only moved on. */
  readonly unbroken?: true;
  /** How the header rows opened the table (`table-header-group-start.ts`). */
  readonly headers: HeaderGroupStart;
  /** The opening row's heights where it stood before it moved here. Null: it did not move. */
  readonly moved: { readonly natural: number; readonly baseline: number } | null;
  /** Set while a merged cell (`w:vMerge`) stands over the page line. */
  readonly since: TableSince | null;
}

/**
 * The pages of a table since the last one that no merge ran into. Merged text, and rows that grow
 * to hold it, belong to all the rows of their merge, so a page inside one follows from the page
 * where the merge started. The filler places those rows again to know how the page opens.
 */
export interface TableSince {
  /** Null: the table starts there. */
  readonly from: TableRowPlace | null;
  readonly pageHoldsContent: boolean;
  readonly pages: readonly TablePageRoom[];
}

export interface TablePageRoom {
  readonly y: number;
  readonly bottom: number;
  /** The bottom without the footnotes of the page, where they took room from the rows. */
  readonly pageBottom?: number;
  /** The row that opened the next page, unless that page went on in a row. */
  readonly endsBefore?: string;
  /** A footnote sent that row on. Its own rules may have kept it. */
  readonly sentOn?: true;
  /** Set where the rows stood beside floats, or anchored some. */
  readonly beside?: RowsBeside;
}

/** The floats that the rows of a page made room for, and the column that the rows stood in. */
export interface RowsBeside {
  readonly zones: readonly ExclusionZone[];
  readonly x: number;
  readonly column: number | undefined;
}

export interface TableCellPlace {
  readonly cell: string;
  readonly at: FlowPlace | null;
  /** As in `FlowToken`, for the paragraphs of this cell: 0 where the cut is inside one. */
  readonly spaceAfter: number;
  /**
   * How many lines and parts of the block at `at` stand on earlier pages; absent for none. They
   * give the lines and the parts that follow their names, and place nothing.
   */
  readonly above?: { readonly lines: number; readonly parts: number };
}

/** A place in a table: the row to go on with, and how far each of its cells has been placed. */
export interface TableRowPlace {
  readonly row: string;
  /** Empty when the row starts on this page. */
  readonly cells: readonly TableCellPlace[];
  readonly carried?: TableCarry;
}

/**
 * A place in the flow of one story: a block, and how much of it earlier pages hold. A paragraph
 * goes on at a model offset, never at a line number: the lines of the rest can break anew.
 */
export interface FlowPlace {
  readonly block: string;
  readonly offset: number;
  /**
   * Lines that start at this offset and stand on earlier pages; absent for none. The lines of a
   * field's result all have the one offset of the field.
   */
  readonly skipped?: number;
  readonly row?: TableRowPlace;
}

/** The rest of a note that the page before could not hold (`note-carry.ts`). */
export interface CarriedNote {
  readonly scope: string;
  readonly at: FlowPlace | null;
  /** The text that opens the note is on an earlier page. */
  readonly opened: boolean;
  /**
   * The note in the package. An edit in the rest of a note moves no place, so a page that goes
   * on with it knows by the node that the text is another one.
   */
  readonly node: object;
}

/** A float, a frame or a page-positioned table that an earlier page owes to this one. */
export interface CarriedFloat {
  readonly id: string;
  readonly kind: 'drawing' | 'table' | 'frame';
  /** How often it was moved on. A float moves on a bounded number of times, then it stays. */
  readonly moves: number;
  readonly row?: TableRowPlace;
  /** The block that anchors it: a change of that changes the pages after its own. */
  readonly anchor?: { readonly id: string };
  /** A drawing as its own page placed it. Only its place across the page and its size count on. */
  readonly record?: AnchoredDrawingRecord;
}

export interface FlowToken {
  /** Null when the story's blocks are placed and only carried content is left. */
  readonly at: FlowPlace | null;
  /**
   * Space after the last paragraph that still joins the space before the next one. A section
   * break does not reset it, also when the next section opens a new sheet.
   */
  readonly spaceAfter: number;
  /** The next paragraph opens its section, so it keeps its space before at the page top. */
  readonly opensSection: boolean;
  /** A blank sheet stands in front, so that the section opens on an odd or an even page. */
  readonly blankBefore?: true;
  readonly notes: readonly CarriedNote[];
  readonly floats: readonly CarriedFloat[];
}

/** The story is placed and nothing is owed: no page follows. */
export function endsFlow(token: FlowToken): boolean {
  return token.at === null && token.notes.length === 0 && token.floats.length === 0;
}

/** Equal plain data, field by field. */
export function sameData(left: unknown, right: unknown): boolean {
  if (left === right) return true;
  if (typeof left !== 'object' || typeof right !== 'object' || !left || !right) return false;
  const [mine, other] = [Object.entries(left), right as Readonly<Record<string, unknown>>];
  return (
    mine.length === Object.keys(right).length &&
    mine.every(([key, value]) => key in other && sameData(value, other[key]))
  );
}

function sameRow(left: TableRowPlace | undefined, right: TableRowPlace | undefined): boolean {
  if (left === right) return true;
  if (!left || !right || left.row !== right.row) return false;
  return (
    sameData(left.carried, right.carried) &&
    left.cells.length === right.cells.length &&
    left.cells.every((cell, at) => {
      const other = right.cells[at]!;
      return (
        cell.cell === other.cell &&
        cell.spaceAfter === other.spaceAfter &&
        sameData(cell.above, other.above) &&
        sameFlowPlace(cell.at, other.at)
      );
    })
  );
}

export function sameFlowPlace(left: FlowPlace | null, right: FlowPlace | null): boolean {
  if (left === right) return true;
  if (!left || !right) return false;
  return (
    left.block === right.block &&
    left.offset === right.offset &&
    left.skipped === right.skipped &&
    sameRow(left.row, right.row)
  );
}

/** Two pages with the same token, blocks and environment are the same page. */
export function sameFlowToken(left: FlowToken, right: FlowToken): boolean {
  return (
    left === right ||
    (sameFlowPlace(left.at, right.at) &&
      left.spaceAfter === right.spaceAfter &&
      left.opensSection === right.opensSection &&
      left.blankBefore === right.blankBefore &&
      left.notes.length === right.notes.length &&
      left.notes.every((note, at) => {
        const other = right.notes[at]!;
        return (
          note.scope === other.scope &&
          note.node === other.node &&
          note.opened === other.opened &&
          sameFlowPlace(note.at, other.at)
        );
      }) &&
      left.floats.length === right.floats.length &&
      left.floats.every((float, at) => {
        const other = right.floats[at]!;
        return (
          float.id === other.id &&
          float.kind === other.kind &&
          float.moves === other.moves &&
          float.anchor === other.anchor &&
          float.record?.x === other.record?.x &&
          float.record?.width === other.record?.width &&
          float.record?.height === other.record?.height &&
          sameRow(float.row, other.row)
        );
      }))
  );
}
