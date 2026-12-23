import { describe, expect, test } from 'bun:test';
import {
  PersistentSequence,
  type Measure,
} from '../../../store/story-index/persistent-sequence.ts';
import type {
  BlockBox,
  BlockProfile,
  BlockRules,
  CellSums,
  ParagraphProfile,
  RowProfile,
  RowSums,
  TableProfile,
} from '../block-box.ts';
import { paragraphOwnSpacing } from '../neighbour-spacing.ts';
import { profileChange } from '../profile-change.ts';

const RULES: BlockRules = {
  ...paragraphOwnSpacing(
    { props: [], contextualSpacing: false, styleId: null },
    undefined,
    undefined
  ),
  spaceAfter: 8,
  keepNext: false,
  keepLines: false,
  widowControl: true,
  breakBefore: false,
  closesSection: null,
  groupKey: '',
  fillKey: '',
  borders: { top: 0, between: 0, betweenGap: 0, bottom: 0 },
};
const paragraph = (
  offsets: readonly number[],
  more: Partial<ParagraphProfile> = {},
  height = 14
): ParagraphProfile => ({
  kind: 'paragraph',
  lines: {
    offsets: Int32Array.from(offsets),
    heights: Float64Array.from({ length: offsets.length - 1 }, () => height),
    hangs: null,
    topTrims: null,
    flags: new Uint8Array(offsets.length - 1),
  },
  rules: RULES,
  notes: [],
  anchors: [],
  ...more,
});

const count = <T, S>(empty: S): Measure<T, S> => ({
  empty,
  measure: () => empty,
  combine: () => empty,
});
const CELL = count<BlockBox, CellSums>({
  height: 0,
  spaceBefore: 0,
  spaceAfter: 0,
  notes: 0,
  anchors: 0,
});
const ROW = count<RowProfile, RowSums>({ height: 0, notes: 0, anchors: 0, columnWidths: [] });
const boxOf = (block: string, profile: BlockProfile): BlockBox => ({
  input: { block, content: {}, widthPt: 100, environment: '' },
  profile,
  reads: [],
});
const row = (at: number, inside: BlockProfile, height = 20): RowProfile => ({
  row: `r${at}`,
  height,
  heightRule: { rule: 'auto', value: 0 },
  cells: [
    {
      cell: `c${at}`,
      insetTop: 0,
      insetBottom: 0,
      blocks: PersistentSequence.from(CELL, [boxOf(`p${at}`, inside)]),
    },
  ],
  repeatsAsHeader: false,
  cantSplit: false,
  keepNext: false,
  mergeBand: null,
  notes: [],
  anchors: [],
  columnWidths: [],
});

describe('profile change', () => {
  test('a key inside a line moves offsets only', () => {
    expect(profileChange(paragraph([0, 40, 80, 95]), paragraph([0, 40, 80, 95]))).toBe('same');
    expect(profileChange(paragraph([0, 40, 80, 95]), paragraph([0, 41, 81, 96]))).toBe('offsets');
  });

  test('another line, height or rule asks for the pages again', () => {
    const before = paragraph([0, 40, 80]);
    expect(profileChange(before, paragraph([0, 40, 80, 85]))).toBe('different');
    expect(profileChange(before, paragraph([0, 40, 80], {}, 15))).toBe('different');
    expect(
      profileChange(before, paragraph([0, 40, 80], { rules: { ...RULES, keepNext: true } }))
    ).toBe('different');
    const spacing = { ...RULES.spacing, contextual: true };
    expect(profileChange(before, paragraph([0, 40, 80], { rules: { ...RULES, spacing } }))).toBe(
      'different'
    );
    const hanging = { ...before.lines, hangs: Float64Array.of(2, 2) };
    expect(profileChange(before, { ...before, lines: hanging })).toBe('different');
  });

  test('a note reference may move along its line, not to another line', () => {
    const cites = (offset: number, line: number): ParagraphProfile =>
      paragraph([0, 40, 80], { notes: [{ note: 'n1', offset, line }] });
    expect(profileChange(cites(10, 0), cites(11, 0))).toBe('same');
    expect(profileChange(cites(39, 0), cites(40, 1))).toBe('different');
  });

  test('a table answers for its cells and reads only rows that are not shared', () => {
    const rows = PersistentSequence.from(
      ROW,
      Array.from({ length: 2000 }, (_, at) => row(at, paragraph([0, 5])))
    );
    const table = (of: TableProfile['rows']): TableProfile => ({
      kind: 'table',
      rows: of,
      grid: [100],
      rules: RULES,
    });
    const edited = (next: RowProfile): TableProfile => table(rows.replace(1200, next));
    expect(profileChange(table(rows), table(rows))).toBe('same');
    expect(profileChange(table(rows), edited(row(1200, paragraph([0, 6]))))).toBe('offsets');
    expect(profileChange(table(rows), edited(row(1200, paragraph([0, 5]), 34)))).toBe('different');
    expect(profileChange(table(rows), table(rows.splice(3, 4, [])))).toBe('different');
  });
});
