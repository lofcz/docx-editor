// Two cells of a row hold a content control each, and the table in the first is wider than its cell,
// so its box reaches over the second one. The caret in the second cell is in the second control.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { paragraphTextOf } from '@docx-editor.dev/core/store';
import { createDocxEditor } from '../docx-editor.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TYPES = 'http://schemas.openxmlformats.org/package/2006/content-types';
const RELS = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';

const text = (value: string) => `<w:p><w:r><w:t>${value}</w:t></w:r></w:p>`;
const control = (tag: string, content: string) =>
  `<w:sdt><w:sdtPr><w:tag w:val="${tag}"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const table = (width: number, cells: readonly string[]) =>
  `<w:tbl><w:tblPr><w:tblW w:w="${width * cells.length}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
  `<w:tblGrid>${cells.map(() => `<w:gridCol w:w="${width}"/>`).join('')}</w:tblGrid><w:tr>` +
  cells.map((cell) => `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${cell}</w:tc>`).join('') +
  '</w:tr></w:tbl>';

function docx(): Uint8Array {
  const wide = table(4000, [text('One'), text('Two')]);
  const body = table(4000, [
    control('left', text('Left') + wide + text('After')),
    control('right', text('Right') + text('Below')),
  ]);
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${TYPES}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${RELS}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}${text('Tail')}</w:body></w:document>`
    ),
  });
}

test('letters go into the cell of the caret when the cell before it holds something wider', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: docx() });
  try {
    const surface = editor.surface!;
    const texts = () =>
      surface.session.paragraphIds().map((id) => paragraphTextOf(surface.session.part(), id));
    const caretAt = (value: string) => {
      const paragraphId = surface.session.paragraphIds()[texts().indexOf(value)]!;
      surface.setSelection({ anchor: { paragraphId, offset: 0 }, head: { paragraphId, offset: 0 } });
      return surface.contentControls.atCaret()?.tag;
    };
    expect(texts()).toEqual(['Left', 'One', 'Two', 'After', 'Right', 'Below', 'Tail']);
    for (const value of ['Left', 'One', 'Two', 'After']) expect(caretAt(value)).toBe('left');
    expect(caretAt('Tail')).toBeUndefined();
    for (const value of ['Right', 'Below']) {
      expect(caretAt(value)).toBe('right');
      expect(editor.exec({ type: 'insertText', text: 'x' }).ok).toBe(true);
    }
    expect(texts()).toEqual(['Left', 'One', 'Two', 'After', 'xRight', 'xBelow', 'Tail']);
  } finally {
    editor.destroy();
    container.remove();
  }
});
