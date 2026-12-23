// The boxes of the body tables of one section.
//
// A box follows from the table's node, the width of its column and the environment, as the box
// of a paragraph does. Its rows are resolved once for a node. An edit in a cell makes a new
// table node; the resolved rows that it did not touch stay the same objects.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { PersistentSequence, type Measure } from '../../store/story-index/persistent-sequence.ts';
import { numberedParagraphsOfBlock } from '../list-block-paragraphs.ts';
import {
  readTableStructure,
  type SemanticTableRow,
  type SemanticTableStructure,
} from '../semantic-table.ts';
import { autofitContextOf } from '../table-autofit-widths.ts';
import { createTableBorderOwnershipBudget } from '../table-borders.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { POSITIONED_TABLE_LAYOUT_BOTTOM_PT } from '../table-flow-row-state.ts';
import { tableOpening } from '../table-opening.ts';
import { rowKeepsWithNext, rowStartsPage } from '../table-row-keeps.ts';
import { createTableVMergeResolveBudget } from '../table-vmerge.ts';
import type {
  BlockBox,
  BoxInput,
  BoxRead,
  RowProfile,
  RowSums,
  TableProfile,
} from './block-box.ts';
import { tableSpacingFacts } from './neighbour-spacing.ts';
import { runTableOnPage, type TableRun } from './table-run.ts';

/** What the tables of a section are laid out with. */
export interface TableBoxInputs {
  /** Without a place in the flow, floats, or sinks for drawings (`stillTableDeps`). */
  readonly deps: TableFlowDeps;
  /** Everything outside a table that can change its rows, as one value to compare. */
  readonly environment: string;
}

/** The resolved rows of a table and what they are placed with. */
export interface TableContent {
  readonly table: OoxmlElement;
  readonly widthPt: number;
  /** Null for a table without a row in this view. */
  readonly structure: SemanticTableStructure | null;
  readonly deps: TableFlowDeps;
  /**
   * The table on one page without an end, at the top. Null when a page ends in the table
   * whatever its height, or when its last row keeps with the content that follows.
   */
  readonly whole: TableRun | null;
  /** Starts another placement: its bounds are whole again, and `part` names its line ids. */
  begin(part: string): void;
}

export interface TableBox extends BlockBox {
  readonly input: BoxInput;
  readonly profile: TableProfile;
}

const contents = new WeakMap<TableProfile, TableContent>();

/** The rows behind a profile that {@link TableBoxes} made. */
export function tableContentOf(profile: TableProfile): TableContent {
  const content = contents.get(profile);
  if (!content) throw new Error('The profile of a table that no box holds');
  return content;
}

const ROW_SUMS: Measure<RowProfile, RowSums> = {
  empty: { height: 0, notes: 0, anchors: 0, columnWidths: [] },
  measure: ({ height, notes, anchors }) => ({
    height,
    notes: notes.length,
    anchors: anchors.length,
    columnWidths: [],
  }),
  combine: (left, right) => ({
    height: left.height + right.height,
    notes: left.notes + right.notes,
    anchors: left.anchors + right.anchors,
    columnWidths: [],
  }),
};

const UNBOUNDED = {
  y: 0,
  x: 0,
  bottom: POSITIONED_TABLE_LAYOUT_BOTTOM_PT,
  pageHoldsContent: false,
};

/** The table as it stands where its place decides nothing. */
function wholeOf(content: TableContent): TableRun | null {
  const { structure, deps } = content;
  const last = structure?.rows.at(-1);
  if (!last || rowKeepsWithNext(last, deps.styleCascade)) return null;
  const { styleCascade, compatibilityMode } = deps;
  if (
    structure!.rows.some((_, at) => rowStartsPage(structure!, at, styleCascade, compatibilityMode))
  )
    return null;
  const run = runTableOnPage(content, null, { ...UNBOUNDED, following: () => undefined }, '');
  return run.next ? null : run;
}

function contentOf(table: OoxmlElement, widthPt: number, inputs: TableBoxInputs): TableContent {
  const borderOwnershipBudget = createTableBorderOwnershipBudget();
  const vMergeResolveBudget = createTableVMergeResolveBudget();
  const { intervalsRemaining } = borderOwnershipBudget;
  const { cellsRemaining } = vMergeResolveBudget;
  let occurrence = '';
  // One object for the table's life: the row probes and the width measurements know it.
  const deps: TableFlowDeps = {
    ...inputs.deps,
    borderOwnershipBudget,
    vMergeResolveBudget,
    pageOccurrenceKey: () => occurrence,
  };
  let whole: TableRun | null | undefined;
  const content: TableContent = {
    table,
    widthPt,
    deps,
    structure: readTableStructure(
      table,
      widthPt,
      0,
      deps.styleCascade,
      deps.displayMode,
      deps.revisionAuthorFilter,
      deps.compatibilityMode,
      autofitContextOf(deps)
    ),
    get whole() {
      return whole === undefined ? (whole = wholeOf(content)) : whole;
    },
    begin(part) {
      occurrence = part;
      borderOwnershipBudget.intervalsRemaining = intervalsRemaining;
      vMergeResolveBudget.cellsRemaining = cellsRemaining;
    },
  };
  return content;
}

const holdsMerge = (row: SemanticTableRow): boolean =>
  row.cells.some((cell) => cell.vMergeContinue || cell.headsVerticalMerge === true);

function profileOf(content: TableContent): TableProfile {
  const { table, structure, deps, whole } = content;
  const { styleCascade } = deps;
  const heights = new Map(whole?.fragment?.rows.map(({ id, box }) => [id, box.height]));
  const rows = (structure?.rows ?? []).map((row): RowProfile => ({
    row: row.id,
    height: heights.get(row.id) ?? 0,
    heightRule: {
      rule: row.height.rule,
      value: row.height.rule === 'auto' ? 0 : row.height.valuePt,
    },
    cells: [],
    repeatsAsHeader: row.isHeader,
    cantSplit: row.cantSplit,
    keepNext: rowKeepsWithNext(row, styleCascade),
    mergeBand: holdsMerge(row) ? row.id : null,
    notes: [],
    anchors: [],
    columnWidths: [],
  }));
  const profile: TableProfile = {
    kind: 'table',
    rows: PersistentSequence.from(ROW_SUMS, rows),
    grid: structure?.columnWidthsPt ?? [],
    rules: {
      spaceBefore: 0,
      spaceAfter: 0,
      spacing: tableSpacingFacts(
        tableOpening(table, deps),
        structure?.float !== undefined,
        styleCascade
      ),
      keepNext: false,
      keepLines: false,
      widowControl: false,
      breakBefore: false,
      closesSection: null,
      groupKey: '',
      fillKey: '',
      borders: { top: 0, between: 0, betweenGap: 0, bottom: 0 },
    },
  };
  contents.set(profile, content);
  return profile;
}

export class TableBoxes {
  private readonly boxes = new WeakMap<OoxmlElement, TableBox>();
  private current: TableBoxInputs | null = null;

  /** A pass begins. Boxes from another environment are made again when somebody asks. */
  enter(inputs: TableBoxInputs): void {
    this.current = inputs;
  }

  boxOf(table: OoxmlElement, widthPt: number): TableBox {
    if (!this.current) throw new Error('No pass has entered this section');
    const { environment, deps } = this.current;
    const known = this.boxes.get(table);
    const reads = markerReads(table, deps);
    if (
      known?.input.widthPt === widthPt &&
      known.input.environment === environment &&
      known.reads.length === reads.length &&
      known.reads.every((read, at) => sameMarker(read, reads[at]!))
    )
      return known;
    const box: TableBox = {
      input: { block: table.id, content: table, widthPt, environment },
      profile: profileOf(contentOf(table, widthPt, this.current)),
      reads,
    };
    this.boxes.set(table, box);
    return box;
  }
}

const sameMarker = (left: BoxRead, right: BoxRead): boolean =>
  left.kind === 'list-marker' && right.kind === 'list-marker' && left.text === right.text;

/** The markers of the list items in the cells. Their room follows from the cells. */
const markerReads = (table: OoxmlElement, deps: TableFlowDeps): readonly BoxRead[] =>
  numberedParagraphsOfBlock(table, deps.styleCascade).map(({ id }) => ({
    kind: 'list-marker',
    text: deps.listItems?.get(id)?.markerText ?? '',
    roomPt: 0,
  }));
