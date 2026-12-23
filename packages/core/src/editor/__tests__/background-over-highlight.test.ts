// A picked background replaces the marker pen (`w:highlight`), which Word paints over shading.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { zipSync, strToU8 } from 'fflate';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import { serializeOoxmlPart } from '@docx-editor.dev/core/store';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006';
const MARKED = '<w:rPr><w:highlight w:val="yellow"/></w:rPr>';
const paragraph = (text: string) => `<w:p><w:r>${MARKED}<w:t>${text}</w:t></w:r></w:p>`;

function withEditor(body: string, run: (editor: DocxEditorInstance, ids: readonly string[]) => void) {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({
    container,
    document: zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${PKG}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${PKG}/relationships"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
      ),
    }),
  });
  try {
    run(editor, editor.surface!.session.paragraphIds());
  } finally {
    editor.destroy();
    container.remove();
  }
}
const xmlOf = (editor: DocxEditorInstance) => serializeOoxmlPart(editor.surface!.session.part());
const red = { val: 'clear', color: 'auto', fill: 'CC0000' };
/** Each run as its text and what lies behind it. */
const behind = (editor: DocxEditorInstance) =>
  [...xmlOf(editor).matchAll(/<w:r>(.*?)<\/w:r>/g)].map(([, run]) => [
    run!.match(/<w:t[^>]*>(.*?)</)?.[1],
    run!.match(/<w:highlight w:val="(\w+)"/)?.[1] ?? null,
    run!.match(/w:fill="(\w+)"/)?.[1] ?? null,
  ]);

test('a background over a selection replaces the marker in every paragraph, as one undo step', () =>
  withEditor(paragraph('Alpha') + paragraph('Beta'), (editor, [first, second]) => {
    const surface = editor.surface!;
    surface.setSelection({
      anchor: { paragraphId: first!, offset: 0 },
      head: { paragraphId: second!, offset: 4 },
    });
    const before = xmlOf(editor);
    expect(surface.setRunProperty('shd', red)).toBeNull();
    expect(behind(editor)).toEqual([
      ['Alpha', 'none', 'CC0000'],
      ['Beta', 'none', 'CC0000'],
    ]);
    expect(editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(xmlOf(editor)).toBe(before);
    expect(surface.setRunProperty('shd')).toBeNull();
    expect(behind(editor)).toEqual([
      ['Alpha', null, null],
      ['Beta', null, null],
    ]);
  }));

test('a background picked at a caret inside a marked word replaces the marker of that word', () =>
  withEditor(paragraph('Alpha beta'), (editor, [id]) => {
    const point = { paragraphId: id!, offset: 2 };
    editor.surface!.setSelection({ anchor: point, head: point });
    expect(editor.surface!.setRunProperty('shd', red)).toBeNull();
    expect(behind(editor)).toEqual([
      ['Alpha', 'none', 'CC0000'],
      [' beta', 'yellow', null],
    ]);
  }));

test('a background and a highlight picked together both stand', () =>
  withEditor(paragraph('Alpha'), (editor, [id]) => {
    const surface = editor.surface!;
    surface.setSelection({
      anchor: { paragraphId: id!, offset: 0 },
      head: { paragraphId: id!, offset: 5 },
    });
    surface.setRunProperties([
      { localName: 'shd', attributes: red },
      { localName: 'highlight', attributes: { val: 'green' } },
    ]);
    expect(behind(editor)).toEqual([['Alpha', 'green', 'CC0000']]);
  }));
