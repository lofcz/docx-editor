// Linked text boxes are edited as one story: a press in the second box puts the caret there, the
// caret goes from one box into the next, and typing moves the text on.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();
import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { createDocxEditor } from '../docx-editor.ts';

const EMU = 12_700;
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';

const box = (at: number, text: string) =>
  '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" relativeHeight="1" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1">' +
  `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${(20 + at * 200) * EMU}</wp:posOffset></wp:positionH>` +
  `<wp:positionV relativeFrom="page"><wp:posOffset>${200 * EMU}</wp:posOffset></wp:positionV><wp:extent cx="${120 * EMU}" cy="${50 * EMU}"/>` +
  `<wp:wrapNone/><wp:docPr id="${at + 1}" name="Box"/><a:graphic><a:graphicData uri="${WPS}"><wps:wsp><wps:cNvSpPr txBox="1"/>` +
  `<wps:spPr><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>${text}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`;

const WORDS = Array.from({ length: 16 }, (_, at) => `word${at}`).join(' ');

function linkedDocx(): Uint8Array {
  const story = `<wps:txbx id="1"><w:txbxContent><w:p><w:r><w:t>${WORDS}</w:t></w:r></w:p></w:txbxContent></wps:txbx>`;
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ' +
        `xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="${WPS}"><w:body>` +
        box(0, story) +
        box(1, '<wps:linkedTxbx id="1" seq="1"/>') +
        '</w:body></w:document>'
    ),
  });
}

test('a press in the second box edits the story there', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: linkedDocx() });
  try {
    const surface = editor.surface!;
    const contents = () => [
      ...container.querySelectorAll<HTMLElement>('.docx-drawing-textbox-content'),
    ];
    const shown = () => contents().map((content) => content.textContent!.trim());
    const before = shown();
    expect(before).toHaveLength(2);
    expect(before[1]).not.toBe('');
    expect(before.join(' ').replace(/\s+/g, ' ')).toBe(WORDS);

    contents()[1]!.dispatchEvent(
      new PointerEvent('pointerdown', { bubbles: true, cancelable: true, button: 0 })
    );
    expect(surface.activeScope().kind).toBe('frame');
    // Both boxes take part in the edit.
    expect(container.querySelectorAll('[data-docx-textbox-active="true"]')).toHaveLength(2);

    const second = surface.layout().pages[0]!.anchoredDrawings![1]!.textboxStory!;
    const block = second.fragments[0]!;
    if (block.kind !== 'paragraph') throw new Error('expected a paragraph');
    const { paragraphId, start } = block.lines[0]!.range;
    const at = { paragraphId, offset: start + 2 };
    surface.setSelection({ anchor: at, head: at });
    const caret = container.querySelector<HTMLElement>('.docx-caret');
    if (caret) expect(caret.closest('.docx-drawing-textbox-content')).toBe(contents()[1]!);
    surface.type('NEW');
    expect(shown()[1]).toContain('NEW');
    expect(shown().join('').replace(/\s+/g, '')).toBe(
      (WORDS.slice(0, start + 2) + 'NEW' + WORDS.slice(start + 2)).replace(/\s+/g, '')
    );
    editor.exec({ type: 'undo' });
    expect(shown()).toEqual(before);
  } finally {
    editor.destroy();
    container.remove();
  }
});
