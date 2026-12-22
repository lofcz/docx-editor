// The row height command: `w:trHeight` (CT_Height, ECMA-376 Part 1, 17.4.80) with
// `w:hRule="atLeast"` (ST_HeightRule, 17.18.37), so a row never clips its content.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import { paragraphTextFromLayout } from '../../layout/semantic-interaction.ts';
import { docx, selectCellRectangle } from './paginated-surface-fixtures.ts';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (text: string, height = '') =>
  `<w:tr>${height && `<w:trPr>${height}</w:trPr>`}<w:tc>${p(text)}</w:tc></w:tr>`;
const TABLE =
  '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid>' +
  row('r0') +
  row('r1', '<w:cantSplit/><w:trHeight w:val="300" w:hRule="exact"/>') +
  row('r2') +
  `</w:tbl>${p('after')}`;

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

function caretIn(editor: DocxEditorInstance, text: string): void {
  const surface = editor.surface!;
  const id = surface.session
    .paragraphIds()
    .find((candidate) => paragraphTextFromLayout(surface.layout(), candidate) === text)!;
  const at = { paragraphId: id, offset: 0 };
  surface.setSelection({ anchor: at, head: at });
}

async function heights(editor: DocxEditorInstance): Promise<(string | null)[]> {
  const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/document.xml']!);
  return (xml.match(/<w:tr\b[\s\S]*?<\/w:tr>/g) ?? []).map((tr) => {
    const height = /<w:trHeight\b[^>]*>/.exec(tr)?.[0];
    return height
      ? `${/w:val="(\d+)"/.exec(height)?.[1]} ${/w:hRule="(\w+)"/.exec(height)?.[1]}`
      : null;
  });
}

test('gives the row at the caret a height that grows with its content, in one undo step', async () => {
  const editor = mount();
  caretIn(editor, 'r0');
  const command = { type: 'setTableRowHeight', heightTwips: 1200 } as const;
  expect(editor.can(command)).toEqual({ ok: true });
  expect(editor.exec(command).ok).toBe(true);
  expect(await heights(editor)).toEqual(['1200 atLeast', '300 exact', null]);
  const table = editor.surface!.layout().pages[0]!.fragments.find((one) => one.kind === 'table');
  expect(table?.kind === 'table' && table.rows[0]!.box.height).toBeCloseTo(60, 0);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(await heights(editor)).toEqual([null, '300 exact', null]);
});

test('changes every selected row and keeps the other row properties', async () => {
  const editor = mount();
  selectCellRectangle(editor.surface!, { row: 0, column: 0 }, { row: 1, column: 0 });
  expect(editor.exec({ type: 'setTableRowHeight', heightTwips: 600 }).ok).toBe(true);
  expect(await heights(editor)).toEqual(['600 atLeast', '600 atLeast', null]);
  const xml = strFromU8(unzipSync(new Uint8Array(await editor.save()))['word/document.xml']!);
  expect(xml).toContain('<w:cantSplit/>');
});

test('a suggested height keeps the old one to reject', () => {
  const editor = mount();
  editor.exec({ type: 'setEditingMode', mode: 'suggesting' });
  caretIn(editor, 'r1');
  expect(editor.can({ type: 'setTableRowHeight', heightTwips: 900 })).toEqual({ ok: true });
});

test('refuses text outside a table and heights outside the format', () => {
  const editor = mount();
  caretIn(editor, 'after');
  expect(editor.can({ type: 'setTableRowHeight', heightTwips: 600 }).ok).toBe(false);
  caretIn(editor, 'r0');
  for (const heightTwips of [0, 19, 31_681, 500.5, Number.NaN])
    expect(editor.can({ type: 'setTableRowHeight', heightTwips })).toMatchObject({
      ok: false,
      code: 'invalidArgs',
    });
});
