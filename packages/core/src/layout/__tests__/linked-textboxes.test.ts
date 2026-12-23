// Text that has no room in a text box goes on in the box linked to it: every line once, in order,
// also inside a paragraph, in boxes of different widths, and after an edit.

import { expect, test } from 'bun:test';
import { TreeDocumentStore, WML_NAMESPACE_URI as W } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
  type SemanticLayout,
} from '../semantic-layout.ts';
import type { AnchoredDrawingRecord } from '../drawing-layout.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';

const EMU = 12_700;
const WORDS = Array.from({ length: 60 }, (_, at) => `w${at}`);

const paragraph = (words: readonly string[]) =>
  `<w:p><w:r><w:t xml:space="preserve">${words.join(' ')}</w:t></w:r></w:p>`;
const STORY = paragraph(WORDS.slice(0, 25)) + paragraph(WORDS.slice(25));

function drawingBox(at: number, width: number, height: number): string {
  const text =
    at === 0
      ? `<wps:txbx id="3"><w:txbxContent>${STORY}</w:txbxContent></wps:txbx>`
      : `<wps:linkedTxbx id="3" seq="${at}"/>`;
  return (
    '<w:p><w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" behindDoc="0" locked="0" allowOverlap="1" layoutInCell="1" relativeHeight="1">' +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="page"><wp:posOffset>${at * 150 * EMU}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="page"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent cx="${width * EMU}" cy="${height * EMU}"/><wp:wrapNone/>` +
    `<wp:docPr id="${at + 1}" name="Box"/><a:graphic><a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp><wps:cNvSpPr txBox="1"/>` +
    `<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></wps:spPr>` +
    `${text}<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0"/></wps:wsp></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r></w:p>`
  );
}

const legacyBox = (at: number, last: boolean, story = at === 0 ? STORY : '', next = at + 1) =>
  `<w:p><w:r><w:pict><v:rect id="Box_${at}" stroked="f" style="position:absolute;margin-left:${at * 150}pt;margin-top:0;width:120pt;height:42pt">` +
  `<v:textbox inset="0,0,0,0"${last ? '' : ` style="mso-next-textbox:#Box_${next}"`}><w:txbxContent>${story}</w:txbxContent></v:textbox></v:rect></w:pict></w:r></w:p>`;

const documentOf = (body: string) =>
  load(
    `<w:document xmlns:w="${W}" xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" ` +
      'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape" ' +
      `xmlns:v="urn:schemas-microsoft-com:vml"><w:body>${body}</w:body></w:document>`
  );

const OPTIONS = {
  measurer: createFixedMeasurer(6, 14),
  geometry: { width: 600, height: 400, margin: { top: 10, bottom: 10, left: 10, right: 10 } },
};

/** The words of each box, from the left. */
function boxes(layout: SemanticLayout): string[][] {
  const drawings: AnchoredDrawingRecord[] = layout.pages.flatMap(
    (page) => page.anchoredDrawings ?? []
  );
  return [...drawings]
    .sort((a, b) => a.x - b.x)
    .map(({ textboxStory }) =>
      (textboxStory?.fragments ?? [])
        .flatMap((block) => (block.kind === 'paragraph' ? block.lines : []))
        .flatMap(({ spans }) =>
          spans
            .map(({ text }) => text)
            .join('')
            .trim()
            .split(/\s+/)
        )
        .filter(Boolean)
    );
}

function layOut(body: string) {
  const part = documentOf(body);
  return boxes(
    layoutSemanticDocument(part, 0, { ...OPTIONS, inlineDrawingLayout: layoutContext(part) })
  );
}

test('the text goes on through all boxes, once and in order', () => {
  const shown = layOut([0, 1, 2].map((at) => drawingBox(at, 120, 42)).join(''));
  expect(shown.map((words) => words.length > 0)).toEqual([true, true, true]);
  // The first box ends inside the first paragraph.
  expect(shown[0]!.length).toBeLessThan(25);
  expect(shown[1]![0]).toBe(`w${shown[0]!.length}`);
  // The last box holds three lines and clips the rest, as a box of its own does.
  const all = shown.flat();
  expect(all).toEqual(WORDS.slice(0, all.length));
});

test('boxes of other widths break the rest at their own width', () => {
  const shown = layOut(drawingBox(0, 90, 42) + drawingBox(1, 140, 200));
  expect(shown[0]!.length).toBeGreaterThan(0);
  expect(shown.flat()).toEqual(WORDS);
});

test('a box with room for all the text leaves the next one empty', () => {
  const shown = layOut(drawingBox(0, 140, 300) + drawingBox(1, 140, 100));
  expect(shown).toEqual([WORDS, []]);
});

test('VML boxes go on by the name of the next one', () => {
  const shown = layOut(legacyBox(0, false) + legacyBox(1, false) + legacyBox(2, true));
  expect(shown.map((words) => words.length > 0)).toEqual([true, true, true]);
  expect(shown.flat()).toEqual(WORDS.slice(0, shown.flat().length));
});

test('a box with text of its own keeps it, also when another or itself is named', () => {
  const own = paragraph(['mine']);
  const named = layOut(legacyBox(0, false) + legacyBox(1, false, own) + legacyBox(2, true));
  // The second box goes on in the third one, which has nothing left to show.
  expect(named[1]).toEqual(['mine']);
  expect(named[2]).toEqual([]);
  expect(layOut(legacyBox(0, false, own, 0) + legacyBox(1, false, own, 1))).toEqual([
    ['mine'],
    ['mine'],
  ]);
});

test('an edit in the first box moves the text of the others', () => {
  const store = new TreeDocumentStore(
    documentOf(drawingBox(0, 120, 42) + '<w:p/>' + drawingBox(1, 120, 300))
  );
  const session = createLayoutSession();
  const now = (kept?: typeof session) => {
    return boxes(
      layoutSemanticDocument(store.part, store.revision, {
        ...OPTIONS,
        inlineDrawingLayout: layoutContext(store.part),
        ...(kept ? { session: kept } : {}),
      })
    );
  };
  const before = now(session);
  const first = store.part.root.children.flatMap(function paragraphs(node): readonly string[] {
    if (node.kind === 'textValue') return [];
    if (node.localName === 'txbxContent') return node.children.map(({ id }) => id);
    return node.children.flatMap(paragraphs);
  })[0]!;
  const typed = store.transact((tx) =>
    tx.apply({ op: 'insertText', paragraphId: first, offset: 0, text: 'new words here ' })
  );
  expect(typed.ok).toBe(true);
  const after = now(session);
  expect(after).toEqual(now());
  expect(after.flat()).toEqual(['new', 'words', 'here', ...WORDS]);
  expect(after[1]!.length).toBeGreaterThan(before[1]!.length);
});
