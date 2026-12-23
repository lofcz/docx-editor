import type { AutomaticTextCss } from './semantic-paint-automatic-text.ts';
import {
  planParagraphPatch,
  retainPaintedParagraph,
  type RepaintParagraph,
} from './semantic-paint-paragraph-children.ts';
import type {
  BlockFragmentRecord,
  LayoutBox,
  PageRecord,
  TableCellFragmentRecord,
  TableFragmentRecord,
  TableRowFragmentRecord,
} from '../layout/semantic-records.ts';
import type { ResolvedCellBorders, TableBorderStrokeRecord } from '../layout/table-borders.ts';
import { sameRowContent } from '../layout/table-row-content.ts';
import {
  moveRelativeBox,
  reflowParagraph,
  type ParagraphReflowPaint,
} from './semantic-paint-paragraph-reflow.ts';
import { sameRecordExcept } from './semantic-paint-record-equality.ts';

/** What a painted table shows, and the elements of its rows in the order of the record. */
interface PaintedTable {
  readonly fragment: TableFragmentRecord;
  readonly rows: readonly HTMLElement[];
}

const tables = new WeakMap<HTMLElement, PaintedTable>();

/**
 * What one painted cell was built from, with direct handles to the elements a geometry
 * change can move: its published border strokes in record order (absent when it painted
 * none) and its block elements in record order, all children of `host`.
 *
 * All of it stands relative to the row, so a row that only moves leaves its cells as they are.
 * `cell` and `row` can then be of an earlier place, with the same places inside the row.
 */
interface PaintedCell {
  readonly cell: TableCellFragmentRecord;
  /** The box of the row that `cell` is of. */
  readonly row: CellOrigin;
  readonly host: HTMLElement;
  readonly strokes: readonly HTMLElement[] | undefined;
  readonly blocks: readonly HTMLElement[];
  /** The automatic text color inside the cell, when its background or an outer cell sets one. */
  readonly automaticText?: AutomaticTextCss;
}

type CellOrigin = Readonly<Pick<LayoutBox, 'x' | 'y'>>;

const cells = new WeakMap<HTMLElement, PaintedCell>();

export function rememberPaintedTable(
  element: HTMLElement,
  fragment: TableFragmentRecord,
  rows: readonly HTMLElement[]
): void {
  tables.set(element, { fragment, rows });
}

/**
 * The painted rows of `fragment` in its element, or undefined where these are not at hand: paint
 * did not make the element, or a table on another page took rows out of it.
 */
function paintedRows(
  element: HTMLElement,
  fragment: TableFragmentRecord
): readonly HTMLElement[] | undefined {
  const painted = tables.get(element);
  if (painted?.fragment.id !== fragment.id || painted.rows.length !== fragment.rows.length)
    return undefined;
  return painted.rows.every((row) => row.parentElement === element) ? painted.rows : undefined;
}

export function rememberPaintedCell(
  element: HTMLElement,
  cell: TableCellFragmentRecord,
  row: CellOrigin,
  host: HTMLElement,
  strokes: readonly HTMLElement[] | undefined,
  blocks: readonly HTMLElement[],
  automaticText?: AutomaticTextCss
): void {
  cells.set(element, { cell, row, host, strokes, blocks, automaticText });
}

export function previousTableElement(
  blocks: ReadonlyMap<BlockFragmentRecord, HTMLElement>,
  fragment: TableFragmentRecord
): HTMLElement | undefined {
  for (const [previous, element] of blocks)
    if (
      previous.kind === 'table' &&
      previous.tableId === fragment.tableId &&
      previous.fragmentIndex === fragment.fragmentIndex
    )
      return element;
  return undefined;
}

/** Cold painters for the parts of a table reuse cannot keep, plus the paragraph paint rules. */
export interface TableRepaint extends ParagraphReflowPaint {
  row(row: TableRowFragmentRecord): HTMLElement;
  cell(cell: TableCellFragmentRecord, rowBox: LayoutBox): HTMLElement;
  /**
   * `automaticText` is the text color of the cell. A nested table receives its previous element,
   * so it can be reused in turn.
   */
  block(
    block: BlockFragmentRecord,
    automaticText: AutomaticTextCss | undefined,
    previous?: HTMLElement
  ): HTMLElement;
  /**
   * Layers painted under the rows, such as gap shading; they replace the old ones. Called only
   * once reuse is accepted, so a refusal paints nothing and leaves the element as it was.
   */
  leading?(): readonly HTMLElement[];
  /** What left another page in this pass; absent for nested tables. */
  moved?: PageMovedRows;
}

const TABLE_GEOMETRY: ReadonlySet<string> = new Set([
  'rows',
  'box',
  'columnEdges',
  'id',
  'fragmentIndex',
]);
// Gap bands and the frame paint from `spacingShading` and `spacingFrame` as the fragment's
// leading layers, not the row. Paint never reads `rowIndex`: a row inserted or deleted above
// renumbers every later row, and those rows must still keep their elements.
const ROW_GEOMETRY: ReadonlySet<string> = new Set([
  'box',
  'cells',
  'spacingShading',
  'spacingFrame',
  'rowIndex',
]);
const CELL_GEOMETRY: ReadonlySet<string> = new Set(['box', 'blocks', 'borders']);
// Paint draws the per-side edges and the stroke records; edge segments are not painted.
const BORDER_GEOMETRY: ReadonlySet<string> = new Set(['strokes', 'edgeSegments']);
const NO_STROKES: readonly TableBorderStrokeRecord[] = [];

/**
 * Put `children` in order after the first `preserved` element children of `parent`, removing
 * every other child after them. Children already in place are not moved.
 */
function reconcileChildren(
  parent: HTMLElement,
  children: readonly HTMLElement[],
  preserved: number
): void {
  let cursor: Element | null = parent.children[preserved] ?? null;
  let inPlace = 0;
  while (inPlace < children.length && cursor === children[inPlace]) {
    cursor = cursor.nextElementSibling;
    inPlace += 1;
  }
  if (inPlace === children.length && cursor === null) return;
  const kept = new Set<Element>(children);
  while (cursor) {
    const next: Element | null = cursor.nextElementSibling;
    if (!kept.has(cursor)) cursor.remove();
    cursor = next;
  }
  cursor = parent.children[preserved + inPlace] ?? null;
  for (let index = inPlace; index < children.length; index += 1) {
    const child = children[index]!;
    if (child === cursor) cursor = cursor.nextElementSibling;
    else parent.insertBefore(child, cursor);
  }
}

/** True when the strokes painted for `before` can be moved to `after`'s geometry. */
function sameBorderPaint(
  before: ResolvedCellBorders | undefined,
  after: ResolvedCellBorders | undefined,
  painted: readonly HTMLElement[] | undefined
): boolean {
  if (before === after) return true;
  if (
    before?.diagonals !== after?.diagonals &&
    ((before?.diagonals?.length ?? 0) > 0 || (after?.diagonals?.length ?? 0) > 0)
  )
    return false;
  if (!before || !after || !sameRecordExcept(before, after, BORDER_GEOMETRY)) return false;
  const a = before.strokes ?? NO_STROKES;
  const b = after.strokes ?? NO_STROKES;
  if (a.length !== b.length) return false;
  if (b.length > 0 && painted?.length !== b.length) return false;
  for (let index = 0; index < b.length; index += 1) {
    const x = a[index]!;
    const y = b[index]!;
    if (x.side !== y.side || x.role !== y.role || x.color !== y.color) return false;
    if (x.cssStyle !== y.cssStyle) return false;
    // A patterned stroke paints its thickness into a border declaration; keep it fixed.
    const horizontal = y.side === 'top' || y.side === 'bottom';
    if (y.cssStyle !== 'solid' && (horizontal ? x.height !== y.height : x.width !== y.width)) {
      return false;
    }
  }
  return true;
}

function moveStrokes(
  painted: readonly HTMLElement[] | undefined,
  before: ResolvedCellBorders | undefined,
  after: ResolvedCellBorders | undefined,
  scale: number
): void {
  const a = before?.strokes ?? NO_STROKES;
  const b = after?.strokes ?? NO_STROKES;
  if (a === b || !painted) return;
  for (let index = 0; index < b.length; index += 1) {
    const x = a[index]!;
    const y = b[index]!;
    const style = painted[index]!.style;
    if (x.x !== y.x) style.left = `${y.x * scale}px`;
    if (x.y !== y.y) style.top = `${y.y * scale}px`;
    if (x.width !== y.width) style.width = `${y.width * scale}px`;
    if (x.height !== y.height) style.height = `${y.height * scale}px`;
  }
}

function blockIndex(blocks: readonly BlockFragmentRecord[], id: string, hint: number): number {
  if (blocks[hint]?.id === id) return hint;
  return blocks.findIndex((block) => block.id === id);
}

/** The cell's block elements for `after`, reusing or moving what `before` painted. */
function reflowBlocks(
  painted: PaintedCell,
  after: TableCellFragmentRecord,
  repaint: TableRepaint
): HTMLElement[] {
  const before = painted.cell;
  const scale = repaint.scale;
  const used = new Set<number>();
  const blocks: HTMLElement[] = [];
  for (let index = 0; index < after.blocks.length; index += 1) {
    const block = after.blocks[index]!;
    const found = blockIndex(before.blocks, block.id, index);
    const prior = found < 0 || used.has(found) ? undefined : before.blocks[found];
    const element = prior ? painted.blocks[found] : undefined;
    if (prior) used.add(found);
    // A changed w:gridCol (CT_TblGridCol, ECMA-376 Part 1 §17.4.16) in
    // w:tblGrid (CT_TblGrid, §17.4.48) can move every w:tr (CT_Row, §17.4.78).
    // Place a retained paragraph in cell pixels. Its size, lines, shading and
    // marker still use the local factor that paintFragment set on it.
    const blockScale =
      prior !== block && prior?.kind === 'paragraph'
        ? scale * (Number(element?.dataset.docxScaled) || 1)
        : scale;
    if (
      prior &&
      element &&
      (prior === block ||
        (prior.kind === 'paragraph' &&
          block.kind === 'paragraph' &&
          reflowParagraph(element, prior, block, repaint, blockScale)))
    ) {
      moveRelativeBox(
        element.style,
        prior.box,
        before.box,
        block.box,
        after.box,
        scale,
        blockScale
      );
      blocks.push(element);
      continue;
    }
    // A nested table goes back through its own painter with its previous element, which
    // positions it for the page; the cell then places it like a fresh block.
    const fresh =
      block.kind === 'table' && prior?.kind === 'table'
        ? repaint.block(block, painted.automaticText, element)
        : repaint.block(block, painted.automaticText);
    fresh.style.left = `${(block.box.x - after.box.x) * scale}px`;
    fresh.style.top = `${(block.box.y - after.box.y) * scale}px`;
    blocks.push(
      block.kind === 'paragraph' && prior?.kind === 'paragraph'
        ? retainPaintedParagraph(element, fresh)
        : fresh
    );
  }
  return blocks;
}

const NO_CELLS: ReadonlySet<string> = new Set(['cells']);
const NO_BLOCKS: ReadonlySet<string> = new Set(['blocks']);
const NO_ROWS: ReadonlySet<string> = new Set(['rows']);

/**
 * Takes `after` as the record of a table that only moved, or answers null when the painted rows
 * are not at hand. The inside of a table stands relative to it, so nothing inside changes.
 */
export function planMovedTable(
  element: HTMLElement,
  before: TableFragmentRecord,
  after: TableFragmentRecord
): (() => void) | null {
  const rows = paintedRows(element, before);
  if (!rows || rows.length !== after.rows.length) return null;
  return () => void tables.set(element, { fragment: after, rows });
}

/**
 * The writes that show `after` in a painted table where only the text of paragraphs differs, or
 * null, with nothing touched.
 */
export function planTableTextPatch(
  element: HTMLElement,
  before: TableFragmentRecord,
  after: TableFragmentRecord,
  scale: number,
  /** Gets the paragraphs that the writes change. */
  changed: Set<string>,
  repaint: RepaintParagraph
): (() => void) | null {
  const rows = paintedRows(element, before);
  if (
    !rows ||
    before.rows.length !== after.rows.length ||
    !sameRecordExcept(before, after, NO_ROWS)
  )
    return null;
  const writes: (() => void)[] = [];
  for (let at = 0; at < after.rows.length; at += 1) {
    const [old, next] = [before.rows[at]!, after.rows[at]!];
    const row = rows[at]!;
    if (old === next) continue;
    if (
      row.children.length !== next.cells.length ||
      old.cells.length !== next.cells.length ||
      !sameRecordExcept(old, next, NO_CELLS)
    )
      return null;
    for (let index = 0; index < next.cells.length; index += 1) {
      if (old.cells[index] === next.cells[index]) continue;
      const cell = row.children[index] as HTMLElement;
      const write = planCellTextPatch(
        cell,
        old.cells[index]!,
        next.cells[index]!,
        next.box,
        scale,
        changed,
        repaint
      );
      if (!write) return null;
      writes.push(write);
    }
  }
  return () => {
    for (const write of writes) write();
    tables.set(element, { fragment: after, rows });
  };
}

function planCellTextPatch(
  element: HTMLElement,
  before: TableCellFragmentRecord,
  after: TableCellFragmentRecord,
  row: LayoutBox,
  scale: number,
  changed: Set<string>,
  repaint: RepaintParagraph
): (() => void) | null {
  const painted = cells.get(element);
  if (
    painted?.cell.id !== before.id ||
    painted.blocks.length !== after.blocks.length ||
    before.blocks.length !== after.blocks.length ||
    !sameRecordExcept(before, after, NO_BLOCKS)
  )
    return null;
  const writes: (() => void)[] = [];
  for (let index = 0; index < after.blocks.length; index += 1) {
    const [old, next] = [before.blocks[index]!, after.blocks[index]!];
    if (old === next) continue;
    const block = painted.blocks[index]!;
    const write =
      old.kind === 'paragraph' && next.kind === 'paragraph'
        ? planParagraphPatch(
            block,
            old,
            next,
            scale * (Number(block.dataset.docxScaled) || 1),
            (fragment) => repaint(fragment, painted.automaticText)
          )
        : old.kind === 'table' && next.kind === 'table'
          ? planTableTextPatch(block, old, next, scale, changed, repaint)
          : null;
    // Layout may place a row anew with equal text in its other cells.
    if (!write && !sameRecordExcept(old, next, NOTHING)) return null;
    if (!write) continue;
    writes.push(write);
    if (next.kind === 'paragraph') changed.add(next.paragraphId);
  }
  return () => {
    for (const write of writes) write();
    cells.set(element, { ...painted, cell: after, row });
  };
}
const NOTHING: ReadonlySet<string> = new Set();

/** Reuse a painted cell for `after`, or refuse with nothing changed. */
function reflowCell(
  element: HTMLElement,
  after: TableCellFragmentRecord,
  afterRow: LayoutBox,
  repaint: TableRepaint
): HTMLElement | null {
  const painted = cells.get(element);
  if (painted?.cell.id !== after.id) return null;
  const { cell: before, row: beforeRow } = painted;
  let { blocks } = painted;
  if (before !== after) {
    if (!sameRecordExcept(before, after, CELL_GEOMETRY)) return null;
    const inert = after.paintInert || after.vMergeContinue;
    if (!inert) {
      if (
        after.textDirection &&
        (before.box.width !== after.box.width || before.box.height !== after.box.height)
      ) {
        return null;
      }
      if (!sameBorderPaint(before.borders, after.borders, painted.strokes)) return null;
      const host = painted.host;
      const preserved = host.children.length - blocks.length;
      if (preserved < 0) return null;
      for (const block of blocks) if (block.parentElement !== host) return null;
      moveStrokes(painted.strokes, before.borders, after.borders, repaint.scale);
      blocks = reflowBlocks(painted, after, repaint);
      reconcileChildren(host, blocks, preserved);
    }
  }
  moveRelativeBox(element.style, before.box, beforeRow, after.box, afterRow, repaint.scale);
  cells.set(element, { ...painted, cell: after, row: afterRow, blocks });
  return element;
}

/** Far below what a screen shows, and above the rounding of two places on the page. */
const SAME_PLACE_PT = 1e-6;

/**
 * Reuse a painted row for `after`, or refuse with nothing changed. A row that shows the same gets
 * its place in the table and nothing else, whatever stands in its cells.
 */
function reflowRow(
  element: HTMLElement,
  before: TableRowFragmentRecord,
  beforeTable: LayoutBox,
  after: TableRowFragmentRecord,
  afterTable: LayoutBox,
  repaint: TableRepaint
): HTMLElement | null {
  if (sameRowContent(before, after)) {
    const top = after.box.y - afterTable.y;
    if (Math.abs(top - (before.box.y - beforeTable.y)) > SAME_PLACE_PT)
      element.style.top = `${top * repaint.scale}px`;
    return element;
  }
  if (!sameRecordExcept(before, after, ROW_GEOMETRY)) return null;
  const painted = element.children;
  if (painted.length !== before.cells.length) return null;
  const used = new Set<number>();
  const cellElements: HTMLElement[] = [];
  for (let index = 0; index < after.cells.length; index += 1) {
    const cell = after.cells[index]!;
    const found =
      before.cells[index]?.id === cell.id
        ? index
        : before.cells.findIndex((candidate) => candidate.id === cell.id);
    const reused =
      found >= 0 && !used.has(found)
        ? reflowCell(painted[found] as HTMLElement, cell, after.box, repaint)
        : null;
    if (reused) used.add(found);
    cellElements.push(reused ?? repaint.cell(cell, after.box));
  }
  reconcileChildren(element, cellElements, 0);
  moveRelativeBox(element.style, before.box, beforeTable, after.box, afterTable, repaint.scale);
  return element;
}

/** Names a row in its table: a header repeats, and a split row goes on under the same id. */
function rowKey(row: TableRowFragmentRecord): string {
  return row.isHeaderRepeat || row.isContinuation
    ? `${row.id}\u0000${row.isHeaderRepeat ? 1 : 0}${row.isContinuation ? 1 : 0}`
    : row.id;
}

/** A painted row of a previous top-level fragment, and what its geometry is relative to. */
interface MovedRow {
  readonly record: TableRowFragmentRecord;
  readonly element: HTMLElement;
  /** The box of the fragment it was painted in: row positions are relative to it. */
  readonly table: LayoutBox;
  /** The tab leader origin of its page, the one page-dependent input a row paints from. */
  readonly tabLeaderOriginXPt: number;
}

/** The pool of {@link createMovedTableRows}, seen from one page. */
export interface PageMovedRows {
  /** The element another page painted for `fragment`, with its rows as they are now, or null. */
  adoptTable(fragment: TableFragmentRecord, repaint: TableRepaint): HTMLElement | null;
  /** The element another page painted for `row`, moved into `fragment`, or null. */
  adopt(
    row: TableRowFragmentRecord,
    fragment: TableFragmentRecord,
    repaint: TableRepaint
  ): HTMLElement | null;
}

/** Tables and rows of the previous pass that a fragment on any page may take; see below. */
export interface MovedTableRows {
  page(tabLeaderOriginXPt: number): PageMovedRows;
}

/** A previous page, as the paint retention keeps it. */
interface PreviousPage {
  readonly record: PageRecord;
  readonly content?: HTMLElement;
  readonly blocks?: ReadonlyMap<BlockFragmentRecord, HTMLElement>;
}

// A drawing element is keyed by the page it is painted on, so a row with one stays there.
const DRAWING = '[data-drawing-node-id],[data-drawing-paragraph-id],img';

/**
 * The painted rows of the previous pass's top-level table fragments that no page keeps, for
 * this pass to move to whichever page they now stand on.
 *
 * A row inserted above a page break pushes one row across every later break, and a page
 * break above a table moves every row to the next page. Reuse inside one page's fragment
 * would paint each of those rows again. A fragment that stands on another page as a whole
 * takes its element along.
 *
 * A row is offered only when its key (row identity plus the repeat and continuation flags)
 * names one row in the previous fragments and one row in the new layout. A header repeat on
 * every page, or a row split onto more pages than before, is not offered. So exactly one new
 * fragment can want an offered element, whether it takes it here or keeps it as its own old
 * row, and no element is placed twice. A fragment has one id in the previous pass and in this one.
 *
 * Capture the w:tr (CT_Row, ECMA-376 Part 1 §17.4.78) sources before the first
 * top-level w:tbl (CT_Tbl, §17.4.37) repaint. Waiting until a row moves is too late.
 * A table repainted earlier in the pass can replace its retained rows. A pass that
 * paints only paragraphs never needs the sources.
 */
export function createMovedTableRows(
  previous: readonly PreviousPage[],
  next: readonly PageRecord[]
): MovedTableRows {
  let pool: MovedTableRows | undefined;
  return {
    page(origin) {
      pool ??= collectTableRows(previous, next);
      return pool.page(origin);
    },
  };
}

/** A painted fragment that its page shows no more. */
interface MovedTable {
  readonly fragment: TableFragmentRecord;
  readonly element: HTMLElement;
  readonly rows: readonly HTMLElement[];
  readonly tabLeaderOriginXPt: number;
  /** A host borrowed the element and has not returned it, so only its rows can go. */
  readonly borrowed: boolean;
}

function collectTableRows(
  previous: readonly PreviousPage[],
  next: readonly PageRecord[]
): MovedTableRows {
  const live = new Set<BlockFragmentRecord>(next.flatMap((page) => page.fragments));
  /** By fragment id. */
  const sources = new Map<string, MovedTable>();
  const taken = new Set<MovedTable>();
  for (const page of previous) {
    const tabLeaderOriginXPt = page.record.contentBox.x - page.record.box.x;
    for (const [fragment, element] of page.blocks ?? []) {
      // Every w:tr (CT_Row, ECMA-376 Part 1 §17.4.78) in a retained
      // w:tbl (CT_Tbl, §17.4.37) is live. None can supply a moved row.
      if (fragment.kind !== 'table' || live.has(fragment)) continue;
      const rows = paintedRows(element, fragment);
      const parent = element.parentElement;
      const borrowed = parent !== null && parent !== page.content;
      if (rows) sources.set(fragment.id, { fragment, element, rows, tabLeaderOriginXPt, borrowed });
    }
  }
  /** By table, then by row. */
  let index: Map<string, Map<string, MovedRow | null>> | undefined;
  const build = (): Map<string, Map<string, MovedRow | null>> => {
    const found = new Map<string, Map<string, MovedRow | null>>();
    for (const { fragment, rows, tabLeaderOriginXPt } of sources.values()) {
      let ofTable = found.get(fragment.tableId);
      if (!ofTable) found.set(fragment.tableId, (ofTable = new Map()));
      for (const [at, record] of fragment.rows.entries()) {
        const key = rowKey(record);
        const moved = { record, element: rows[at]!, table: fragment.box, tabLeaderOriginXPt };
        ofTable.set(key, ofTable.has(key) ? null : moved);
      }
    }
    const wanted = new Set<string>();
    for (const fragment of live) {
      const ofTable = fragment.kind === 'table' ? found.get(fragment.tableId) : undefined;
      if (fragment.kind !== 'table' || !ofTable) continue;
      for (const row of fragment.rows) {
        const key = rowKey(row);
        if (!ofTable.has(key)) continue;
        const wish = `${fragment.tableId}\u0000${key}`;
        if (wanted.has(wish)) ofTable.set(key, null);
        wanted.add(wish);
      }
    }
    return found;
  };
  return {
    page: (tabLeaderOriginXPt) => ({
      adoptTable(fragment, repaint) {
        const found = sources.get(fragment.id);
        if (
          !found ||
          taken.has(found) ||
          found.borrowed ||
          found.tabLeaderOriginXPt !== tabLeaderOriginXPt ||
          found.element.querySelector(DRAWING)
        )
          return null;
        const reused = reflowTableFragment(found.element, fragment, repaint);
        if (reused) taken.add(found);
        return reused;
      },
      adopt(row, fragment, repaint) {
        index ??= build();
        const ofTable = index.get(fragment.tableId);
        const key = rowKey(row);
        const found = ofTable?.get(key);
        if (
          !found ||
          found.tabLeaderOriginXPt !== tabLeaderOriginXPt ||
          found.element.querySelector(DRAWING)
        )
          return null;
        const reused = reflowRow(
          found.element,
          found.record,
          found.table,
          row,
          fragment.box,
          repaint
        );
        if (reused) ofTable!.delete(key);
        return reused;
      },
    }),
  };
}

/** The row element another page painted for `row`, moved into `fragment`, or null. */
export function adoptMovedRow(
  row: TableRowFragmentRecord,
  fragment: TableFragmentRecord,
  repaint: TableRepaint
): HTMLElement | null {
  return repaint.moved?.adopt(row, fragment, repaint) ?? null;
}

/**
 * Repaint a table fragment into the element painted for its previous record.
 *
 * Rows, cells and cell paragraphs are kept by identity; an unchanged one stays as it is, one
 * whose geometry moved is updated in place, and anything else is painted fresh. This is what
 * keeps typing that widens a column from rebuilding every visible cell. A row new to this
 * fragment can come from another page's fragment (`createMovedTableRows`). Refuses, returning
 * null with nothing changed, when the element has no retained record or a table-level paint
 * input changed.
 */
export function reflowTableFragment(
  element: HTMLElement,
  fragment: TableFragmentRecord,
  repaint: TableRepaint
): HTMLElement | null {
  const previous = tables.get(element);
  if (!previous) return null;
  const before = previous.fragment;
  if (!sameRecordExcept(before, fragment, TABLE_GEOMETRY)) return null;
  if (before.fragmentIndex !== fragment.fragmentIndex)
    element.dataset.fragmentIndex = String(fragment.fragmentIndex);
  // A key two old rows share names neither: both repaint rather than guess.
  const candidates = new Map<string, readonly [TableRowFragmentRecord, HTMLElement] | null>();
  for (const [at, row] of previous.rows.entries()) {
    const record = before.rows[at]!;
    const key = rowKey(record);
    candidates.set(key, candidates.has(key) ? null : [record, row]);
  }
  const rows: HTMLElement[] = [];
  for (const row of fragment.rows) {
    const key = rowKey(row);
    const candidate = candidates.get(key);
    candidates.delete(key);
    const reused = candidate
      ? reflowRow(candidate[1], candidate[0], before.box, row, fragment.box, repaint)
      : adoptMovedRow(row, fragment, repaint);
    rows.push(reused ?? repaint.row(row));
  }
  const scale = repaint.scale;
  const style = element.style;
  if (before.box.x !== fragment.box.x) style.left = `${fragment.box.x * scale}px`;
  if (before.box.y !== fragment.box.y) style.top = `${fragment.box.y * scale}px`;
  if (before.box.width !== fragment.box.width) style.width = `${fragment.box.width * scale}px`;
  if (before.box.height !== fragment.box.height) style.height = `${fragment.box.height * scale}px`;
  reconcileChildren(element, [...(repaint.leading?.() ?? []), ...rows], 0);
  tables.set(element, { fragment, rows });
  return element;
}
