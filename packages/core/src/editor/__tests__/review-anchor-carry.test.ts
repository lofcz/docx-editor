// A card asks for the anchor of its paragraph, and the answer comes from the pages that name it.
// It must equal the anchor among all anchors of the layout, including both pages of a split
// paragraph (p, CT_P, ECMA-376 Part 1, 17.3.1.22).

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { createDocxEditor } from '../docx-editor.ts';
import { reviewAnchorParts } from '../../layout/review-anchor-pages.ts';
import { reviewPosition } from '../../layout/review-support.ts';
import { paragraphFragmentsOf } from '../../layout/semantic-records.ts';
import { createAnchorIndex, selectionReviewAnchor } from '../docx-editor-anchors.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

const paragraph = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;

function docx(): Uint8Array {
  const body = [
    ...Array.from({ length: 40 }, (_, index) => paragraph(`Line ${index}`)),
    // Long enough to break across a page.
    paragraph(Array.from({ length: 400 }, (_, index) => `word${index}`).join(' ')),
    ...Array.from({ length: 40 }, (_, index) => paragraph(`After ${index}`)),
  ].join('');
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
  });
}

test('the anchors after a keystroke equal the ones built from scratch', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: docx() });
  try {
    const surface = editor.surface!;
    const anchors = createAnchorIndex();
    const ids = surface.session.paragraphIds();
    const first = surface.layout();
    expect(first.pages.length).toBeGreaterThan(2);
    let previous = anchors(first);
    // The split paragraph, then a paragraph on a later page, then one on the first page.
    for (const position of [40, 60, 3]) {
      const paragraphId = ids[position]!;
      const at = { paragraphId, offset: 2 };
      surface.setSelection({ anchor: at, head: at });
      surface.type('x');
      const layout = surface.layout();
      const carried = anchors(layout);
      expect(carried).not.toBe(previous);
      const fresh = createAnchorIndex()(layout);
      expect([...carried.entries()].sort()).toEqual([...fresh.entries()].sort());
      const splitId = ids[40]!;
      const selected = selectionReviewAnchor(layout, splitId, () => {
        throw new Error('A split body paragraph should not need the complete review index.');
      });
      const fragments = layout.pages.flatMap((page) =>
        paragraphFragmentsOf(page)
          .filter((f) => f.paragraphId === splitId)
          .map((f) => ({ page, f }))
      );
      expect(fragments.length).toBeGreaterThan(1);
      const { page, f } = fragments.at(-1)!;
      const line = f.lines.at(-1)!;
      for (const offset of [line.range.start, line.range.end]) {
        const expected = { pageIndex: page.index, y: page.contentBox.y + line.box.y };
        expect(reviewPosition(carried.get(splitId)!, splitId, offset)).toEqual(expected);
        expect(reviewPosition(fresh.get(splitId)!, splitId, offset)).toEqual(expected);
        expect(reviewPosition(selected!, splitId, offset)).toEqual(expected);
      }
      const anchor = { paragraphId: splitId, offset: line.range.start };
      const head = { paragraphId: splitId, offset: line.range.end };
      surface.setSelection({ anchor: head, head: anchor });
      expect(editor.getSelectionPlacement()).toEqual({
        pageIndex: page.index,
        anchorY: page.contentBox.y + line.box.y,
      });
      previous = carried;
    }
  } finally {
    editor.destroy();
    container.remove();
  }
});

test('the anchor of one paragraph is the one among all anchors, after Enter and undo too', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: docx() });
  try {
    const surface = editor.surface!;
    const anchorsOf = createAnchorIndex();
    const check = () => {
      const layout = surface.layout();
      const all = new Map(createAnchorIndex()(layout));
      const read = anchorsOf(layout);
      const ids = [...surface.session.paragraphIds(), 'nowhere'];
      const shown = (anchor: ReturnType<typeof read.get>) =>
        anchor && { anchor, parts: reviewAnchorParts(anchor) };
      expect(ids.map((id) => shown(read.get(id)))).toEqual(ids.map((id) => shown(all.get(id))));
      expect(all.size).toBe(ids.length - 1);
    };
    check();
    const steps = [
      () => surface.splitParagraph(),
      () => surface.type('new'),
      () => surface.undo(),
      () => surface.deleteBackward(),
      () => surface.undo(),
      () => surface.redo(),
    ];
    for (const position of [40, 70, 2])
      for (const step of steps) {
        const at = { paragraphId: surface.session.paragraphIds()[position]!, offset: 0 };
        surface.setSelection({ anchor: at, head: at });
        step();
        check();
      }
  } finally {
    editor.destroy();
    container.remove();
  }
});
