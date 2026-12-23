import { describe, expect, test } from 'bun:test';
import { createLayoutSession } from '../layout-session.ts';
import {
  cite,
  citedOn,
  layoutProbe,
  noteLines,
  opensOn,
  pages,
  tbl,
  tr,
} from './footnote-row-band-fixtures.ts';
import { para } from './table-row-keep-fixtures.ts';

const notes = new Map([[1, 2]]);
const firstRow = tbl([tr({ name: 'R1', note: 1 })]);

function keptTable(blank = cite(''), extra = '', headingKeeps = true) {
  const fullRow = (content: string) =>
    '<w:tr><w:tc><w:tcPr><w:tcW w:w="6000" w:type="dxa"/><w:gridSpan w:val="2"/></w:tcPr>' +
    content +
    '</w:tc></w:tr>';
  const cited = cite('Ref', 1).replace('</w:p>', '<w:r><w:br/><w:t>More</w:t></w:r></w:p>');
  return tbl([
    fullRow(cite('Heading', undefined, headingKeeps ? '<w:keepNext/>' : '')),
    fullRow(para('Line', 9) + blank + cited + cite('Tail') + extra),
  ]);
}

describe('page breaks at table footnote references', () => {
  test('the first row follows its note across edits to the preceding paragraph', () => {
    const session = createLayoutSession();
    for (const [rev, n] of [10, 7, 10].entries()) {
      const body = para('Intro', n) + firstRow;
      const laid = layoutProbe(body, notes, session, rev + 1);
      const target = n === 7 ? 0 : 1;
      expect(citedOn(laid.layout, 1)).toBe(target);
      expect(noteLines(laid.layout, target, 1)).toBe(2);
      expect(pages(laid.layout)).toEqual(pages(layoutProbe(body, notes).layout));
    }
  });

  test('an opening row stays with the kept paragraph above it', () => {
    const laid = layoutProbe(cite('Heading', undefined, '<w:keepNext/>') + firstRow, notes);
    expect(citedOn(laid.layout, 1)).toBe(0);
    expect(opensOn(laid.layout, 1)).toBe(0);
  });

  test('the outer row can split below a complete nested table', () => {
    const nested = tbl([tr({ name: 'N', note: 1 })]);
    const laid = layoutProbe(tbl([tr({ name: 'O', second: nested + para('Tail', 16) })]), notes);
    expect(pages(laid.layout)).toEqual([
      'Oa Na Nb1 Tail1 Tail2 Tail3 Tail4 Tail5 Tail6 Tail7 Tail8 | 1',
      'Tail9 Tail10 Tail11 Tail12 Tail13 Tail14 Tail15 Tail16 | ',
    ]);
    expect(noteLines(laid.layout, 0, 1)).toBe(2);
  });

  test('a short row keeps its whole box around a nested reference', () => {
    const nested = tbl([tr({ name: 'N', note: 1 })]);
    const laid = layoutProbe(tbl([tr({ name: 'O', second: nested + para('Tail', 2) })]), notes);
    expect(noteLines(laid.layout, 0, 1)).toBe(2);
  });

  test('the start of the row stays with the heading when the reference moves', () => {
    const laid = layoutProbe(keptTable(), notes, undefined, 1, 11);
    expect(pages(laid.layout)).toEqual([
      'Heading Line1 Line2 Line3 Line4 Line5 Line6 Line7 Line8 Line9 | ',
      'Ref1 More Tail | 1',
    ]);
    expect(noteLines(laid.layout, 1, 1)).toBe(2);
  });

  // Here the line used to stay behind and its note opened on the next page. Word's own page breaks
  // in rows with footnotes stand above such a line, whatever stands around it
  // (`flow/fill/__tests__/row-lines-with-notes.test.ts`).
  test('the line goes on with its note below any text and with any rest of the row', () => {
    for (const body of [
      keptTable(cite('Content')),
      keptTable(cite(''), para('End', 16)),
      keptTable(cite(''), '', false),
    ]) {
      const laid = layoutProbe(body, notes, undefined, 1, 11);
      expect(citedOn(laid.layout, 1)).toBe(1);
      expect(noteLines(laid.layout, 1, 1)).toBe(2);
    }
  });
});
