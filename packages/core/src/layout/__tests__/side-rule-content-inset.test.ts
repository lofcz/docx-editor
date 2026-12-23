// The room of a cell between its side rules (`w:tcBorders`, ECMA-376 Part 1, 17.4.66). Neighbouring
// cells share a rule, and each keeps half of it, whether it is drawn through, dotted or dashed. In a
// form that Word saved, a word fits a cell with dotted rules by 0.25 pt, and Word breaks the pages of
// its tables where that word takes one line.

import { expect, test } from 'bun:test';
import { borderContentInset } from '../table-cell-geometry.ts';

const rule = (style: 'single' | 'thick' | 'dotted' | 'dashed' | 'double') =>
  ({ state: 'edge', style, color: null, widthPt: 1 }) as const;

test('a side rule of one stroke takes half its width from the cell', () => {
  for (const style of ['single', 'thick', 'dotted', 'dashed'] as const)
    expect([style, borderContentInset(5.4, rule(style), false, true)]).toEqual([style, 5.9]);
});

test('without collapsed borders the cell keeps the whole rule', () => {
  expect(borderContentInset(5.4, rule('dotted'))).toBeCloseTo(6.4, 5);
});
