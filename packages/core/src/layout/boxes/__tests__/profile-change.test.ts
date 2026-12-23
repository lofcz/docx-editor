import { describe, expect, test } from 'bun:test';
import { PersistentSequence } from '../../../store/story-index/persistent-sequence.ts';
import type { BlockRules, ParagraphProfile, TableProfile } from '../block-box.ts';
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
  emptyMark: null,
  frame: null,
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

  test('another box of a table asks for its pages again', () => {
    const table = (): TableProfile => ({
      kind: 'table',
      rows: PersistentSequence.from({ empty: 0, measure: () => 1, combine: (a, b) => a + b }, [
        { row: 'r', repeatsAsHeader: false, cantSplit: false, keepNext: false },
      ]),
      rules: RULES,
    });
    const before = table();
    expect(profileChange(before, before)).toBe('same');
    expect(profileChange(before, table())).toBe('different');
    expect(profileChange(before, paragraph([0, 5]))).toBe('different');
  });
});
