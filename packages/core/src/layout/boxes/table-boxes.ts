// The boxes of the body tables of one section.
//
// A box follows from the table's node, the width of its column and the environment, as the box
// of a paragraph does. Its rows are resolved once for a node. An edit in a cell makes a new
// table node; the resolved rows that it did not touch stay the same objects.

import { flattenContentControls, type OoxmlElement } from '@docx-editor.dev/core/store';
import { PersistentSequence, type Measure } from '../../store/story-index/persistent-sequence.ts';
import { numberedParagraphsOfBlock } from '../list-block-paragraphs.ts';
import { tableListItemToken } from '../list-marker-reuse.ts';
import type { ExclusionZone } from '../drawing-exclusion.ts';
import { readTableStructure, type SemanticTableStructure } from '../semantic-table.ts';
import { autofitContextOf } from '../table-autofit-widths.ts';
import { createTableBorderOwnershipBudget } from '../table-borders.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { tableOpening } from '../table-opening.ts';
import { rowKeepsWithNext } from '../table-row-keeps.ts';
import { createTableVMergeResolveBudget } from '../table-vmerge.ts';
import type { BlockBox, BoxInput, BoxRead, RowProfile, TableProfile } from './block-box.ts';
import { tableSpacingFacts } from './neighbour-spacing.ts';
import { emptyMemory, memoryAfter, type TableMemory } from './table-memory.ts';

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
  /** How far the view moves the table in from the left edge of its column. */
  readonly insetPt: number;
  /** What the pages of this table keep for the next ones. */
  readonly memory: TableMemory;
  readonly shown: ShownInRows;
  /** Starts another placement: its bounds are whole again, and `part` names its line ids. */
  begin(part: string): void;
  /**
   * Set beside floats: the rows of an earlier page are placed again, among the floats of that page.
   * Null for the page itself.
   */
  among?(zones: readonly ExclusionZone[] | null): void;
}

/** What the cells show of the rest of the document (`block-tokens.ts`). */
interface ShownInRows {
  /** The environment without it, and all of it as one value. */
  readonly environment: string;
  readonly whole: string;
  /** The value of each row that shows something. */
  readonly ofRow: ReadonlyMap<string, string>;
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

const ROW_COUNT: Measure<RowProfile, number> = {
  empty: 0,
  measure: () => 1,
  combine: (left, right) => left + right,
};

function contentOf(
  table: OoxmlElement,
  widthPt: number,
  insetPt: number,
  inputs: TableBoxInputs,
  before: TableContent | null,
  shown: ShownInRows
): TableContent {
  const borderOwnershipBudget = createTableBorderOwnershipBudget();
  const vMergeResolveBudget = createTableVMergeResolveBudget();
  const { intervalsRemaining } = borderOwnershipBudget;
  const { cellsRemaining } = vMergeResolveBudget;
  let occurrence = '';
  let rowBoxes: TableMemory['rowBoxes'] | null = null;
  // One object for the table's life: the row probes and the width measurements know it.
  const deps: TableFlowDeps = {
    ...inputs.deps,
    borderOwnershipBudget,
    vMergeResolveBudget,
    pageOccurrenceKey: () => occurrence,
    onCellBreakKey: (key) => rowBoxes?.hear(key),
  };
  const structure = readTableStructure(
    table,
    widthPt,
    0,
    deps.styleCascade,
    deps.displayMode,
    deps.revisionAuthorFilter,
    deps.compatibilityMode,
    autofitContextOf(deps)
  );
  const memory =
    before?.structure && structure
      ? memoryAfter(before.structure, before.memory, structure, deps, ({ id }) => {
          return before.shown.ofRow.get(id) === shown.ofRow.get(id);
        })
      : emptyMemory();
  ({ rowBoxes } = memory);
  return {
    ...{ table, widthPt, insetPt, deps, structure, memory, shown },
    begin(part) {
      occurrence = part;
      borderOwnershipBudget.intervalsRemaining = intervalsRemaining;
      vMergeResolveBudget.cellsRemaining = cellsRemaining;
    },
  };
}

function profileOf(content: TableContent): TableProfile {
  const { table, structure, deps } = content;
  const { styleCascade } = deps;
  const rows = (structure?.rows ?? []).map((row): RowProfile => ({
    row: row.id,
    repeatsAsHeader: row.isHeader,
    cantSplit: row.cantSplit,
    keepNext: rowKeepsWithNext(row, styleCascade),
  }));
  const profile: TableProfile = {
    kind: 'table',
    rows: PersistentSequence.from(ROW_COUNT, rows),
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
      emptyMark: null,
      frame: null,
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
  /** The last box of each table, whose rows and pages an edited table goes on with. */
  private readonly last = new Map<string, WeakRef<TableBox>>();
  private current: TableBoxInputs | null = null;

  /** The names in the break cache of the lines in the cells of the last tables. */
  *breakKeys(): Iterable<string> {
    for (const box of this.last.values()) {
      const profile = box.deref()?.profile;
      if (profile) yield* tableContentOf(profile).memory.rowBoxes.breakKeys();
    }
  }

  /** A pass begins. Boxes from another environment are made again when somebody asks. */
  enter(inputs: TableBoxInputs): void {
    this.current = inputs;
  }

  /**
   * `insetPt`: the view keeps that much room on the left of the table in its column. `tokens`: what
   * the cells show of the rest of the document (`block-tokens.ts`), and what those of one row do.
   */
  boxOf(
    table: OoxmlElement,
    widthPt: number,
    insetPt = 0,
    tokens = '',
    tokensOfRow = (_row: OoxmlElement): string => tokens
  ): TableBox {
    if (!this.current) throw new Error('No pass has entered this section');
    const { deps } = this.current;
    const { environment } = this.current;
    const reads = markerReads(table, deps);
    const edge = edgeOf(table, deps);
    /** All but the table's own content is as it was. */
    const stands = (box: TableBox | undefined): box is TableBox =>
      box?.input.widthPt === widthPt &&
      tableContentOf(box.profile).insetPt === insetPt &&
      tableContentOf(box.profile).shown.environment === environment &&
      sameEdge(edgeOf(table, tableContentOf(box.profile).deps), edge) &&
      box.reads.length === reads.length &&
      box.reads.every((read, at) => sameMarker(read, reads[at]!));
    const known = this.boxes.get(table);
    if (stands(known) && tableContentOf(known.profile).shown.whole === tokens) return known;
    const last = this.last.get(table.id)?.deref();
    const before = stands(last) ? tableContentOf(last.profile) : null;
    const shown = {
      ...{ environment, whole: tokens },
      ofRow: shownOfRows(table, tokens, tokensOfRow, before),
    };
    const box: TableBox = {
      input: { block: table.id, content: table, widthPt, environment: environment + tokens },
      profile: profileOf(contentOf(table, widthPt, insetPt, this.current, before, shown)),
      reads,
    };
    this.boxes.set(table, box);
    this.last.set(table.id, new WeakRef(box));
    return box;
  }
}

const rowsOf = (table: OoxmlElement): readonly OoxmlElement[] =>
  flattenContentControls(table.children).filter(
    (row): row is OoxmlElement => row.kind === 'tableRow'
  );

/** Where all of it is as it was, only the rows with other content are asked again. */
function shownOfRows(
  table: OoxmlElement,
  whole: string,
  tokensOfRow: (row: OoxmlElement) => string,
  before: TableContent | null
): ReadonlyMap<string, string> {
  const shown = new Map<string, string>();
  if (whole === '') return shown;
  const known = before?.shown.whole === whole ? before : null;
  const same = new Set<OoxmlElement>(known ? rowsOf(known.table) : []);
  for (const row of rowsOf(table)) {
    const token = same.has(row) ? known!.shown.ofRow.get(row.id) : tokensOfRow(row);
    if (token) shown.set(row.id, token);
  }
  return shown;
}

/** What the first cell reads from outside the table: the block above, and the document's start. */
function edgeOf(table: OoxmlElement, deps: TableFlowDeps) {
  const { rowId, paragraph } = tableOpening(table, deps);
  const lead = rowId === undefined ? undefined : deps.tableTopLeads?.get(rowId);
  const opensDocument = paragraph !== undefined && paragraph.id === deps.documentFirstParagraphId;
  return { style: lead?.style, opensDocument };
}

const sameEdge = (left: ReturnType<typeof edgeOf>, right: ReturnType<typeof edgeOf>): boolean =>
  left.style === right.style && left.opensDocument === right.opensDocument;

const sameMarker = (left: BoxRead, right: BoxRead): boolean =>
  left.kind === 'list-marker' && right.kind === 'list-marker' && left.shape === right.shape;

/** The markers of the list items in the cells. Their room follows from the cells. */
const markerReads = (table: OoxmlElement, deps: TableFlowDeps): readonly BoxRead[] =>
  numberedParagraphsOfBlock(table, deps.styleCascade).map(({ id }) => ({
    kind: 'list-marker',
    shape: tableListItemToken(id, deps.listItems),
    roomPt: 0,
  }));
