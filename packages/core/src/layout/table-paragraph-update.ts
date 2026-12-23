// New text in one paragraph of a table whose lines stay as many and as high.
//
// Then everything around the paragraph stays: its cell, the row, the borders and the page. So the
// paragraph alone is placed again, and its lines go where the old ones stood. A paragraph that
// does not match the old one line by line takes the way of its whole row
// (`table-text-update.ts`) or a pass.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { bodyLineId } from './body-line-id.ts';
import type {
  BlockFragmentRecord,
  LineRecord,
  PageRecord,
  ParagraphFragmentRecord,
  TableFragmentRecord,
} from './semantic-records.ts';
import { placeParagraphOfCell, type TableFlowDeps } from './semantic-table-layout.ts';
import type {
  SemanticTableCell,
  SemanticTableRow,
  SemanticTableStructure,
} from './semantic-table.ts';
import { finalizedWithHeadroom, withBudgetProof } from './table-budget-proof.ts';
import { registerEditedTableCellBreakKeys } from './table-cell-break-keys.ts';
import { editableTableParagraph } from './table-ordinary-paragraph.ts';
import { breakKeyOf, withLines } from './table-row-geometry-reuse.ts';

/** A row on one of its pages. */
export interface RowOnPage {
  readonly page: PageRecord;
  readonly fragment: TableFragmentRecord;
  readonly index: number;
}

/** The rows around the edit, before and after it. */
export interface ChangedRow {
  readonly structure: SemanticTableStructure;
  readonly previous: SemanticTableRow;
  readonly row: SemanticTableRow;
}

interface CellPlace {
  readonly cell: number;
  readonly block: number;
}

/** The one paragraph that differs, or null. */
function changedParagraph(previous: SemanticTableRow, row: SemanticTableRow): CellPlace | null {
  let found: CellPlace | null = null;
  if (previous.cells.length !== row.cells.length) return null;
  for (let cell = 0; cell < row.cells.length; cell += 1) {
    const [before, after] = [previous.cells[cell]!.blocks, row.cells[cell]!.blocks];
    if (before === after) continue;
    if (before.length !== after.length) return null;
    for (let block = 0; block < after.length; block += 1) {
      if (before[block] === after[block]) continue;
      if (found || before[block]!.id !== after[block]!.id) return null;
      found = { cell, block };
    }
  }
  return found;
}

interface Shown extends RowOnPage {
  /** The place of the paragraph in its cell on this page. */
  readonly at: number;
  readonly old: ParagraphFragmentRecord;
}

/** The paragraph on the one page that shows all of it, or null. */
function shownWhole(rows: readonly RowOnPage[], cell: number, id: string): Shown | null {
  let shown: Shown | null = null;
  for (const place of rows) {
    const blocks = place.fragment.rows[place.index]!.cells[cell]?.blocks ?? [];
    const at = blocks.findIndex((block) => block.kind === 'paragraph' && block.paragraphId === id);
    if (at < 0) continue;
    const old = blocks[at] as ParagraphFragmentRecord;
    if (shown || !old.paragraphEnd || old.fragmentIndex > 0 || old.clipToBox) return null;
    shown = { ...place, at, old };
  }
  return shown;
}

/** The space that the block above the paragraph leaves in the cell, or null when it is not here. */
function spaceAbove(
  cell: SemanticTableCell,
  block: number,
  above: BlockFragmentRecord | undefined,
  { styleCascade }: TableFlowDeps
): number | null {
  if (block === 0) return 0;
  if (above?.kind !== 'paragraph' || above.paragraphId !== cell.blocks[block - 1]!.id) return null;
  return styleCascade?.fixedParagraphSpacing ? 0 : above.spacing.after;
}

const sameLine = (old: LineRecord, next: LineRecord): boolean =>
  old.box.height === next.box.height &&
  old.box.x === next.box.x &&
  old.box.width === next.box.width &&
  old.baseline === next.baseline &&
  old.leading === next.leading &&
  old.trailingSpacing === next.trailingSpacing &&
  old.breakAfter === next.breakAfter &&
  old.manualBreakAfter === next.manualBreakAfter;

/** `next` where `old` stands, or null when their lines are not as many and as high. */
function inPlaceOf(
  old: ParagraphFragmentRecord,
  next: ParagraphFragmentRecord
): ParagraphFragmentRecord | null {
  const isAligned = old.alignment === 'center' || old.alignment === 'right';
  if (
    old.lines.length !== next.lines.length ||
    old.box.x !== next.box.x ||
    old.box.width !== next.box.width ||
    Math.abs(old.box.height - next.box.height) > 0.001 ||
    // The marker of a centered line moves with its text.
    (old.marker && isAligned)
  )
    return null;
  const lines: LineRecord[] = [];
  for (const [index, line] of next.lines.entries()) {
    const was = old.lines[index]!;
    if (!sameLine(was, line) || line.drawings) return null;
    const { y } = was.box;
    if (line.spans.some((span) => span.box.y !== line.box.y)) return null;
    lines.push(
      y === line.box.y
        ? line
        : {
            ...line,
            spans: line.spans.map((span) => ({ ...span, box: { ...span.box, y } })),
            box: { ...line.box, y },
          }
    );
  }
  const { box, marker, bottomBorder, borders, shadingBox } = old;
  return withLines(
    {
      ...next,
      box,
      ...(marker ? { marker } : {}),
      ...(bottomBorder ? { bottomBorder } : {}),
      ...(borders ? { borders } : {}),
      ...(shadingBox ? { shadingBox } : {}),
    },
    lines
  );
}

let observer: { updates: number } | null = null;

/** @internal Counts the paragraphs that took the place of the old one, for tests. */
export function cellParagraphUpdateTestRecorder(): { readonly updates: number; dispose(): void } {
  const counts = { updates: 0 };
  observer = counts;
  return {
    get updates() {
      return counts.updates;
    },
    dispose() {
      if (observer === counts) observer = null;
    },
  };
}

/**
 * The pages with the new paragraph where the old one stood. `other-lines`: it has more or fewer
 * lines now. Null where the row or a pass has to decide.
 */
export function updateCellParagraph(
  before: OoxmlElement,
  after: OoxmlElement,
  pages: readonly PageRecord[],
  deps: TableFlowDeps,
  { structure, previous, row }: ChangedRow,
  rows: readonly RowOnPage[]
) {
  const changed = changedParagraph(previous, row);
  const cell = changed && row.cells[changed.cell]!;
  if (
    !cell ||
    cell.vMergeContinue ||
    cell.textDirection !== 'horizontal' ||
    deps.pageExclusionZones?.().length ||
    cell.blocks.some((block) => block.kind !== 'paragraph')
  )
    return null;
  const was = previous.cells[changed.cell]!.blocks[changed.block]!;
  const now = cell.blocks[changed.block]!;
  if (!editableTableParagraph(was, true) || !editableTableParagraph(now, true)) return null;
  const shown = shownWhole(rows, changed.cell, now.id);
  if (!shown) return null;
  const { page, fragment, index, at, old } = shown;
  const oldRow = fragment.rows[index]!;
  // The lines of a repeated header row have names of their own on every page.
  if (oldRow.isHeaderRepeat || page.anchoredDrawings?.length || !finalizedWithHeadroom(fragment))
    return null;
  const oldCell = oldRow.cells[changed.cell]!;
  const above = spaceAbove(cell, changed.block, oldCell.blocks[at - 1], deps);
  if (above === null) return null;

  const [oldKeys, newKeys] = [new Set<string>(), new Set<string>()];
  const place = (of: SemanticTableRow, keys: Set<string>) =>
    placeParagraphOfCell(
      {
        row: of,
        cell: of.cells[changed.cell]!,
        at: changed.block,
        box: oldCell.box,
        columns: structure.columnWidthsPt.length,
        cellSpacingPt: structure.cellSpacingPt,
        top: old.box.y,
        spaceAbove: above,
      },
      { ...deps, nextLineId: bodyLineId, onCellBreakKey: (key) => keys.add(key) }
    );
  const placed = place(row, newKeys);
  if (placed && placed.lines.length !== old.lines.length) return 'other-lines';
  const next = placed && inPlaceOf(old, placed);
  if (!next) return null;
  const oldKey = breakKeyOf(old, was);
  if (oldKey !== undefined) oldKeys.add(oldKey);
  else place(previous, oldKeys);
  registerEditedTableCellBreakKeys(after, before, oldKeys, newKeys);
  if (observer) observer.updates += 1;

  const cells = oldRow.cells.slice();
  const blocks = oldCell.blocks.slice();
  blocks[at] = next;
  cells[changed.cell] = { ...oldCell, blocks };
  const tableRows = fragment.rows.slice();
  tableRows[index] = { ...oldRow, cells };
  const replacement = withBudgetProof({ ...fragment, rows: tableRows }, true);
  return {
    pages: pages.map((of) =>
      of === page
        ? { ...of, fragments: of.fragments.map((f) => (f === fragment ? replacement : f)) }
        : of
    ),
    lineDelta: 0,
    replacements: new Map<BlockFragmentRecord, BlockFragmentRecord>([[fragment, replacement]]),
    textStructure: structure,
  };
}
