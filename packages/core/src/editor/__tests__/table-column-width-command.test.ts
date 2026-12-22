// The column width command: `w:gridCol` (CT_TblGridCol, ECMA-376 Part 1, 17.4.16). Only the
// selected columns change, so the table takes the difference.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import { docx, selectCellRectangle } from './paginated-surface-fixtures.ts';

const cell = (text: string, width: number) =>
  `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
const row = (name: string) =>
  `<w:tr>${[2000, 3000, 1000].map((width, index) => cell(`${name}${index}`, width)).join('')}</w:tr>`;
const TABLE =
  '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="3000"/><w:gridCol w:w="1000"/></w:tblGrid>' +
  `${row('a')}${row('b')}</w:tbl><w:p><w:r><w:t>after</w:t></w:r></w:p>`;

const editors: DocxEditorInstance[] = [];
afterEach(() => {
  for (const editor of editors.splice(0)) editor.destroy();
});

function mount(): DocxEditorInstance {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: docx(TABLE), author: 'Writer' });
  if (!editor.surface) throw new Error('surface failed to mount');
  editors.push(editor);
  return editor;
}

async function widths(editor: DocxEditorInstance) {
  const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/document.xml']!);
  return {
    grid: [...xml.matchAll(/<w:gridCol w:w="(\d+)"/g)].map((match) => Number(match[1])),
    table: Number(/<w:tblW\b[^>]*w:w="(\d+)"/.exec(xml)?.[1]),
  };
}

test('changes the selected column only, and one undo restores the table', async () => {
  const editor = mount();
  selectCellRectangle(editor.surface!, { row: 0, column: 1 }, { row: 0, column: 1 });
  expect(editor.exec({ type: 'setTableColumnWidth', widthTwips: 1500 }).ok).toBe(true);
  expect(await widths(editor)).toEqual({ grid: [2000, 1500, 1000], table: 4500 });
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(await widths(editor)).toEqual({ grid: [2000, 3000, 1000], table: 6000 });
});

test('gives every selected column the same width', async () => {
  const editor = mount();
  selectCellRectangle(editor.surface!, { row: 0, column: 1 }, { row: 1, column: 2 });
  expect(editor.exec({ type: 'setTableColumnWidth', widthTwips: 2400 }).ok).toBe(true);
  expect((await widths(editor)).grid).toEqual([2000, 2400, 2400]);
});

test('refuses widths the table cannot hold', () => {
  const editor = mount();
  selectCellRectangle(editor.surface!, { row: 0, column: 0 }, { row: 0, column: 0 });
  for (const widthTwips of [0, -20, 31_000, Number.NaN])
    expect(editor.can({ type: 'setTableColumnWidth', widthTwips })).toMatchObject({
      ok: false,
      code: 'invalidArgs',
    });
});
