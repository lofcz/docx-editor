// The neighbour of a paragraph, read from the pages around it, is the neighbour in the whole order.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { docx } from '../../editor/__tests__/paginated-surface-fixtures.ts';
import { mountPaginatedSurface } from '../../editor/paginated-surface.ts';
import { bodyParagraphBeside, documentOrder } from '../document-order.ts';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (rows: number) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr/>${p('Vlevo')}</w:tc><w:tc><w:tcPr/>${p('Nahoře')}${p('Dole')}</w:tc></w:tr>`.repeat(
    rows
  ) +
  '</w:tbl>';

test('paragraphs beside each other across pages, tables and split paragraphs', () => {
  const long = 'Žluťoučký kůň úpěl ďábelské ódy. '.repeat(60);
  const body = [1, 2, 3, 4].map((at) => p(`Krátký ${at}`) + p(long) + p(long) + table(30)).join('');
  const mounted = mountPaginatedSurface(document.createElement('div'), docx(body + p('Konec')), {
    scale: 1,
  });
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  try {
    const layout = surface.layout();
    expect(layout.pages.length).toBeGreaterThan(4);
    const order = documentOrder(layout);
    expect(order.length).toBe(4 * (3 + 90) + 1);
    for (const [at, id] of order.entries()) {
      expect(bodyParagraphBeside(layout, id, -1)).toBe(order[at - 1]);
      expect(bodyParagraphBeside(layout, id, 1)).toBe(order[at + 1]);
    }
    expect(bodyParagraphBeside(layout, 'no such paragraph', 1)).toBeUndefined();
  } finally {
    surface.destroy();
  }
});
