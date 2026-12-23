// The boxes of the body tables of one section.
//
// A box follows from the table's node, the width of its column and the environment, as the box
// of a paragraph does. Its rows are resolved once for a node. An edit in a cell makes a new
// table node; the resolved rows that it did not touch stay the same objects.

import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { PersistentSequence, type Measure } from '../../store/story-index/persistent-sequence.ts';
import { numberedParagraphsOfBlock } from '../list-block-paragraphs.ts';
import { readTableStructure, type SemanticTableStructure } from '../semantic-table.ts';
import { autofitContextOf } from '../table-autofit-widths.ts';
import { createTableBorderOwnershipBudget } from '../table-borders.ts';
import type { TableFlowDeps } from '../table-flow-deps.ts';
import { tableOpening } from '../table-opening.ts';
import { rowKeepsWithNext } from '../table-row-keeps.ts';
import { createTableVMergeResolveBudget } from '../table-vmerge.ts';
import type { BlockBox, BoxInput, BoxRead, RowProfile, TableProfile } from './block-box.ts';
import { tableSpacingFacts } from './neighbour-spacing.ts';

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

const ROW_COUNT: Measure<RowProfile, number> = {
  empty: 0,
  measure: () => 1,
  combine: (left, right) => left + right,
};

function contentOf(
  table: OoxmlElement,
  widthPt: number,
  insetPt: number,
  inputs: TableBoxInputs
): TableContent {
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
  return {
    table,
    widthPt,
    insetPt,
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
  private current: TableBoxInputs | null = null;

  /** A pass begins. Boxes from another environment are made again when somebody asks. */
  enter(inputs: TableBoxInputs): void {
    this.current = inputs;
  }

  /** `insetPt`: the view keeps that much room on the left of the table in its column. */
  boxOf(table: OoxmlElement, widthPt: number, insetPt = 0): TableBox {
    if (!this.current) throw new Error('No pass has entered this section');
    const { environment, deps } = this.current;
    const known = this.boxes.get(table);
    const reads = markerReads(table, deps);
    if (
      known?.input.widthPt === widthPt &&
      tableContentOf(known.profile).insetPt === insetPt &&
      known.input.environment === environment &&
      known.reads.length === reads.length &&
      known.reads.every((read, at) => sameMarker(read, reads[at]!))
    )
      return known;
    const box: TableBox = {
      input: { block: table.id, content: table, widthPt, environment },
      profile: profileOf(contentOf(table, widthPt, insetPt, this.current)),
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