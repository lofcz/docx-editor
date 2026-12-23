import { expect, test } from 'bun:test';
import { type SemanticTableRow } from '../semantic-table.ts';
import { rowKeepsWithNext, rowStartsPage } from '../table-row-keeps.ts';
import { rowFacts, rowFactsTestRecorder } from '../table-row-facts.ts';
import {
  retargetSharedGridLineSideRules,
  withSharedGridLineSideRules,
  type SideRuleTableShape,
} from '../legacy-table-side-rules.ts';

// Unit fixture: three rows whose cells have a simple side rule.
const NONE = { state: 'none' } as const;
const RULE = { state: 'edge', style: 'single', color: null, widthPt: 1 } as const;
const unitRows = (): SemanticTableRow[] =>
  Array.from({ length: 3 }, (_, row) => ({
    id: `r${row}`,
    isHeader: false,
    cells: [0, 1].map((column) => ({
      id: `c${row}-${column}`,
      gridColumn: column,
      gridSpan: 1,
      vMergeContinue: false,
      textDirection: 'horizontal',
      blocks: [],
      borders: { top: NONE, bottom: NONE, left: RULE, right: RULE },
    })),
  })) as unknown as SemanticTableRow[];
const narrow: SideRuleTableShape = {
  compatibilityMode: 15,
  depth: 0,
  bidiVisual: false,
  floating: false,
  cellSpacingPt: 0,
  widthType: 'dxa',
  alignment: 'left',
  layoutFixed: false,
  indentPt: 0,
  columnWidthsPt: [100, 100],
  containerWidthPt: 300,
};

test('side-rule copies share answers, and other copies do not', () => {
  const shared = withSharedGridLineSideRules(unitRows(), narrow);
  const keeps = shared.rows.map((row) => rowKeepsWithNext(row, undefined));
  const structure = { rows: shared.rows } as never;
  const breaks = shared.rows.map((_, index) => rowStartsPage(structure, index, undefined, 15));

  const reads = rowFactsTestRecorder();
  const widened = retargetSharedGridLineSideRules(shared.rows, narrow, [100, 250]);
  expect(widened.rows.every((row, index) => row !== shared.rows[index])).toBe(true);
  expect(widened.rows.map((row) => rowKeepsWithNext(row, undefined))).toEqual(keeps);
  const copies = { rows: widened.rows } as never;
  expect(widened.rows.map((_, index) => rowStartsPage(copies, index, undefined, 15))).toEqual(
    breaks
  );
  expect(widened.rows[0]!.cells[0]!.centeredSideRules).toBeUndefined();
  expect([reads.keepsWithNext, reads.breaksPageBefore]).toEqual([0, 0]);

  // A copy that is not a side-rule copy, such as a text edit, finds its own answers.
  const edited = { ...widened.rows[0]! };
  expect(rowKeepsWithNext(edited, undefined)).toBe(keeps[0]!);
  expect(reads.keepsWithNext).toBe(1);
  reads.dispose();

  // The record holds answers only, so a copy never keeps its source alive.
  for (const value of Object.values(rowFacts(widened.rows[0]!)))
    expect(value === undefined || typeof value !== 'object').toBe(true);
});
