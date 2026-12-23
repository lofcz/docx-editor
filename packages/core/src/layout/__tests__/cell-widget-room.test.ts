// The room that the view keeps for a widget over a paragraph in a table cell
// (`block-reservations.ts`). It counts as content of the cell, so the row grows with it.

import { expect, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { createBlockReservationState } from '../block-reservations.ts';
import { watchedRows } from '../boxes/__tests__/watched-rows.ts';
import { shown } from '../flow/__tests__/document-stories.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import type { SemanticLayout, TableRowFragmentRecord } from '../semantic-records.ts';
import { load } from './table-row-keep-fixtures.ts';

const measurer = createFixedMeasurer(6, 12);
const p = (text: string): string =>
  '<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="240" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (...cells: string[]): string =>
  `<w:tr>${cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join('')}</w:tr>`;
const table = (rows: readonly string[]): string =>
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  `<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>${rows.join('')}</w:tbl>`;

/** The paragraph of the body, or of a cell, with this text. */
function idOf(part: OoxmlPart, text: string): string {
  const search = (
    node: OoxmlPart['root'] | OoxmlPart['root']['children'][number]
  ): string | null => {
    if (node.kind === 'textValue') return null;
    if (node.kind === 'paragraph' && JSON.stringify(node).includes(`"${text}"`)) return node.id;
    for (const child of node.children) {
      const found = search(child);
      if (found) return found;
    }
    return null;
  };
  return search(part.root)!;
}

function documentOf(body: string) {
  const part = load(body);
  const state = createBlockReservationState();
  const live = { session: createLayoutSession(), cache: createParagraphLayoutCache<never>() };
  let revision = 0;
  const lay = (options = {}): SemanticLayout =>
    layoutSemanticDocument(part, (revision += 1), {
      ...{ measurer, compatibilityMode: 15, blockReservations: state.option() },
      ...options,
    });
  return {
    reserve: (heights: Readonly<Record<string, number>>) =>
      state.set(
        new Map(Object.entries(heights).map(([text, height]) => [idOf(part, text), height]))
      ),
    /** The pages after the change, which are those of a fresh layout. */
    pages(): SemanticLayout {
      const layout = lay(live);
      expect(plain(layout)).toEqual(plain(lay()));
      return layout;
    },
    live: (): SemanticLayout => lay(live),
  };
}
const plain = (layout: SemanticLayout): unknown => JSON.parse(JSON.stringify(shown(layout)));

const rowsOn = ({ pages }: SemanticLayout, page = 0): readonly TableRowFragmentRecord[] =>
  pages[page]!.fragments.flatMap((block) => (block.kind === 'table' ? block.rows : []));
const textsIn = ({ cells }: TableRowFragmentRecord): readonly string[] =>
  cells.map(({ blocks }) =>
    blocks
      .flatMap((block) => (block.kind === 'paragraph' ? block.lines : []))
      .map(({ spans }) => spans.map(({ text }) => text).join(''))
      .join('|')
  );
const yOf = ({ pages }: SemanticLayout, text: string): number =>
  pages[0]!.fragments.find(
    (block) => block.kind === 'paragraph' && JSON.stringify(block).includes(text)
  )!.box.y;

test('the row is as high as the widget needs, and what follows moves by as much', () => {
  const document = documentOf(
    table([row(p('a') + p('b'), p('c')), row(p('d'), p('e'))]) + p('After')
  );
  const before = document.pages();
  document.reserve({ a: 100 });
  const after = document.pages();
  const [was, now] = [rowsOn(before), rowsOn(after)];
  expect(now[0]!.box.height).toBeCloseTo(was[0]!.box.height + 100, 5);
  expect(now[1]!.box.height).toBeCloseTo(was[1]!.box.height, 5);
  expect(yOf(after, 'After')).toBeCloseTo(yOf(before, 'After') + 100, 5);
  // The paragraph itself stays as high as its text, and the one below it makes room.
  const [first, second] = now[0]!.cells[0]!.blocks;
  expect(first!.box.height).toBeCloseTo(12, 5);
  expect(second!.box.y - first!.box.y).toBeCloseTo(112, 5);
  // The higher cell decides.
  document.reserve({ c: 30, d: 8 });
  expect(rowsOn(document.pages())[0]!.box.height).toBeCloseTo(was[0]!.box.height + 18, 5);
  document.reserve({});
  expect(plain(document.pages())).toEqual(plain(before));
});

test('a measured widget lays out its own row alone', () => {
  const document = documentOf(
    table(Array.from({ length: 200 }, (_, at) => row(p(`left${at}`), p(`right${at}`))))
  );
  document.live();
  const rows = watchedRows();
  document.reserve({ left7: 40 });
  document.live();
  expect(rows.mock.calls.length).toBe(1);
  rows.mockRestore();
});

test('a widget that does not fit goes to the next page with its paragraph', () => {
  // Three lines are left below the text.
  const room = documentOf(p('text')).pages().pages[0]!.contentBox.height;
  const count = Math.floor(room / 12) - 3;
  const lines = Array.from({ length: count }, (_, at) => p(`line${at}`)).join('');
  const document = documentOf(lines + table([row(p('widget'), p('beside') + p('more'))]));
  const texts = (page: number): string => rowsOn(document.live(), page).flatMap(textsIn).join();
  expect(texts(0)).toBe('widget,beside|more');
  document.reserve({ widget: 60 });
  const [last] = rowsOn(document.pages(), 1);
  expect(texts(0)).not.toContain('widget');
  expect(texts(1)).toContain('widget');
  expect(last!.box.height).toBeGreaterThanOrEqual(72);
});

test('a widget higher than a page is cut at the bottom of its page', () => {
  const document = documentOf(p('Before') + table([row(p('widget'), p('beside'))]) + p('After'));
  document.reserve({ widget: 2000 });
  const { pages } = document.pages();
  const texts = pages.map(({ fragments }) => JSON.stringify(fragments));
  expect(texts.filter((text) => text.includes('"widget"'))).toHaveLength(1);
  expect(texts.filter((text) => text.includes('"After"'))).toHaveLength(1);
  for (const [at, { contentBox }] of pages.entries())
    for (const { box } of rowsOn({ pages } as SemanticLayout, at))
      expect(box.y + box.height).toBeLessThanOrEqual(contentBox.height + 0.01);
});
