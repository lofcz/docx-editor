// A line in a cell goes to the next page with its note, as a line of the body does.
//
// Word stores where its pages end (`w:lastRenderedPageBreak`). In a document of the World Bank with
// long rows and many footnotes, three such breaks stand inside a cell just above a line whose note
// has no room left, below as many lines as the page can hold.

import { describe, expect, test } from 'bun:test';
import {
  cite,
  citedOn,
  layoutProbe,
  noteLines,
  opensOn,
  pages,
  tbl,
  tr,
  type RowSpec,
} from '../../../__tests__/footnote-row-band-fixtures.ts';
import { para } from '../../../__tests__/table-row-keep-fixtures.ts';

const INTRO = para('INTRO', 2);
/** The second cell cites note 1 below `above` lines. */
const row = (above: number, below = 2, spec: Partial<RowSpec> = {}) =>
  tr({
    name: 'R',
    second: para('L', above) + cite('Ref', 1) + (below > 0 ? para('M', below) : ''),
    ...spec,
  });
const lines = (count: number, from = 1) =>
  Array.from({ length: count }, (_, at) => `L${from + at}`).join(' ');

for (const mode of [15, 14])
  describe(`rows that a note splits in compatibility mode ${mode}`, () => {
    const lay = (body: string, notes: ReadonlyMap<number, number>) =>
      layoutProbe(body, notes, undefined, 1, mode).layout;

    test('the row ends above the line whose note has no room', () => {
      const layout = lay(INTRO + tbl([row(8)]), new Map([[1, 4]]));
      expect(pages(layout)).toEqual([`INTRO1 INTRO2 Ra ${lines(8)} | `, 'Ref1 M1 M2 | 1']);
      expect(noteLines(layout, 1, 1)).toBe(4);
    });

    test('a row that opens its page ends above such a line too', () => {
      const layout = lay(tbl([row(10)]), new Map([[1, 3]]));
      expect(pages(layout)).toEqual([`Ra ${lines(10)} | `, 'Ref1 M1 M2 | 1']);
    });

    test('so does the rest of a row that an earlier page began', () => {
      const layout = lay(INTRO + tbl([row(20)]), new Map([[1, 3]]));
      expect(citedOn(layout, 1)).toBe(2);
      expect(opensOn(layout, 1)).toBe(2);
    });

    test('and a row that keeps with the next one', () => {
      const kept = row(8, 2, { first: cite('Ra', undefined, '<w:keepNext/>') });
      const layout = lay(INTRO + tbl([kept, tr({ name: 'S' })]), new Map([[1, 4]]));
      expect(citedOn(layout, 1)).toBe(1);
      expect(opensOn(layout, 1)).toBe(1);
    });

    test('the next page repeats the header rows above the rest', () => {
      const header = tr({ name: 'H', trPr: '<w:tblHeader/>' });
      const layout = lay(para('INTRO', 1) + tbl([header, row(8)]), new Map([[1, 4]]));
      expect(pages(layout)).toEqual([`INTRO1 Ha Hb Ra ${lines(8)} | `, 'Ha Hb Ref1 M1 M2 | 1']);
    });

    test('a row that may not split goes on as a whole', () => {
      const whole = row(7, 1, { trPr: '<w:cantSplit/>' });
      const layout = lay(INTRO + tbl([whole]), new Map([[1, 1]]));
      expect(pages(layout)).toEqual(['INTRO1 INTRO2 | ', `Ra ${lines(7)} Ref1 M1 | 1`]);
    });

    test('a line that opens its row takes the row along', () => {
      const layout = lay(para('INTRO', 11) + tbl([row(0, 3)]), new Map([[1, 2]]));
      expect(citedOn(layout, 1)).toBe(1);
      expect(opensOn(layout, 1)).toBe(1);
    });

    test('a line far down in one cell does not take the room of a higher one beside it', () => {
      const first = para('F', 7) + cite('Low', 1) + para('G', 6);
      const second = para('S', 1) + cite('High', 2) + para('T', 1);
      const notes = new Map([
        [1, 2],
        [2, 2],
      ]);
      const layout = lay(INTRO + tbl([tr({ name: 'R', first, second })]), notes);
      // Seven lines of the first cell stand above the note of the second one.
      expect(pages(layout)[0]).toBe('INTRO1 INTRO2 F1 F2 F3 F4 F5 F6 F7 S1 High2 T1 | 2');
      expect(citedOn(layout, 1)).toBe(1);
      expect(opensOn(layout, 1)).toBe(1);
    });

    test('two notes in one row can end two pages', () => {
      const twice = tr({
        name: 'R',
        second: para('L', 9) + cite('Ref', 1) + para('M', 7) + cite('Other', 2) + para('N', 2),
      });
      const notes = new Map([
        [1, 1],
        [2, 5],
      ]);
      const layout = lay(INTRO + tbl([twice]), notes);
      for (const note of [1, 2]) expect(opensOn(layout, note)).toBe(citedOn(layout, note));
      expect(pages(layout).join(' ')).toContain('N2');
    });
  });
