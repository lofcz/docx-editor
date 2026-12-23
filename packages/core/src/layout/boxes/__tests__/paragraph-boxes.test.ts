// The box of a paragraph says what the flow found, and the same input gives the same box.

import { describe, expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { findNode } from '../../../store/package/ooxml-edit.ts';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
  type LayoutSession,
  type SemanticLayout,
} from '../../index.ts';
import { measuredParagraphTestRecorder } from '../../paragraph-break-request.ts';
import type { SectionPrepass } from '../../section-prepass-types.ts';
import { LINE_FLAGS } from '../block-box.ts';
import type { PreparedParagraph } from '../paragraph-lines.ts';
import { profileChange } from '../profile-change.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 300,
  height: 160,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const measurer = createFixedMeasurer(6, 14);

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (content: string, properties = '') =>
  `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ''}${content}</w:p>`;
const words = (count: number) => 'some words of text '.repeat(count);

interface Laid {
  readonly part: OoxmlPart;
  readonly session: LayoutSession;
  lay(part: OoxmlPart): SemanticLayout;
}

function open(body: string): Laid {
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache<never>({ maxEntries: 500 });
  let revision = 0;
  const lay = (part: OoxmlPart) =>
    layoutSemanticDocument(part, (revision += 1), { measurer, geometry, session, cache });
  const part = load(body);
  lay(part);
  return { part, session, lay };
}

const preparedOf = (session: LayoutSession) => (session.prepass as SectionPrepass).prepared;
function paragraphAt(session: LayoutSession, at: number): PreparedParagraph {
  const entry = preparedOf(session)[at];
  if (entry?.kind !== 'paragraph') throw new Error('no paragraph');
  return entry;
}
const boxesOf = (session: LayoutSession) => session.boxes!.paragraphs;

const DOCUMENT =
  paragraph(text(words(9)), '<w:spacing w:before="120" w:line="360" w:lineRule="auto"/>') +
  paragraph('<w:r><w:br w:type="page"/></w:r>' + text('after')) +
  paragraph('') +
  paragraph(text(words(20)), '<w:keepNext/>') +
  paragraph(
    text('boxed'),
    '<w:pBdr><w:top w:val="single" w:sz="8" w:space="4"/></w:pBdr><w:spacing w:after="200"/>'
  );

describe('the boxes of paragraphs', () => {
  test('a profile has the lines that the flow placed', () => {
    const { part, session, lay } = open(DOCUMENT);
    const layout = lay(part);
    const prepared = preparedOf(session);
    for (const entry of prepared) {
      if (entry.kind !== 'paragraph') continue;
      const { lines, rules } = boxesOf(session).boxOf(entry).profile;
      const placed = layout.pages.flatMap((page) =>
        page.fragments.flatMap((fragment) =>
          fragment.kind === 'paragraph' && fragment.paragraphId === entry.paragraph.id
            ? fragment.lines
            : []
        )
      );
      expect([...lines.heights]).toEqual(placed.map(({ box }) => box.height));
      expect([...lines.offsets]).toEqual([
        ...placed.map(({ range }) => range.start),
        placed.at(-1)!.range.end,
      ]);
      expect([...(lines.hangs ?? lines.heights.map(() => 0))]).toEqual(
        placed.map(({ trailingSpacing }) => trailingSpacing ?? 0)
      );
      expect(rules.keepNext).toBe(entry.keeps.keepNext);
      expect(rules.spaceBefore).toBe(entry.spacing.before);
      expect(rules.spaceAfter).toBe(entry.spacing.after);
    }
    const flags = prepared.map((_, at) => [
      ...boxesOf(session).boxOf(paragraphAt(session, at)).profile.lines.flags,
    ]);
    expect(flags[1]![0]).toBe(LINE_FLAGS.pageBreakAfter | LINE_FLAGS.onlyBreak);
    expect(flags[4]).toEqual([0]);
    expect(
      boxesOf(session).boxOf(paragraphAt(session, 4)).profile.rules.borders.top
    ).toBeGreaterThan(0);
  });

  test('the same input gives the same box, and an undo gives the old one', () => {
    const { part, session, lay } = open(DOCUMENT);
    const boxes = boxesOf(session);
    const before = boxes.boxOf(paragraphAt(session, 0));
    expect(boxes.boxOf(paragraphAt(session, 0))).toBe(before);
    const id = before.input.block;
    const typed = applyTreeOp(part, { op: 'insertText', paragraphId: id, offset: 2, text: 'x' });
    if (!typed.ok) throw new Error('not typed');
    lay(typed.part);
    const after = boxes.boxOf(paragraphAt(session, 0));
    expect(after).not.toBe(before);
    expect(profileChange(before.profile, after.profile)).toBe('offsets');
    lay(part);
    expect(boxes.boxOf(paragraphAt(session, 0))).toBe(before);
  });

  test('a pass takes the lines of a box that is there', () => {
    const { part, session, lay } = open(DOCUMENT);
    const entry = paragraphAt(session, 3);
    const box = boxesOf(session).boxOf(entry);
    const { block } = box.input;
    const typed = applyTreeOp(part, { op: 'insertText', paragraphId: block, offset: 2, text: 'x' });
    if (!typed.ok) throw new Error('not typed');
    const content = findParagraph(typed.part, block);
    boxesOf(session).boxOf(entry, content, box);
    const measured = measuredParagraphTestRecorder();
    const layout = lay(typed.part);
    const { paragraphIds } = measured;
    measured.dispose();
    expect(paragraphIds).not.toContain(block);
    expect(layout.pages).toEqual(
      layoutSemanticDocument(typed.part, 9, { measurer, geometry }).pages
    );
  });
});

function findParagraph(part: OoxmlPart, id: string) {
  const node = findNode(part, id);
  if (node?.kind !== 'paragraph') throw new Error('no paragraph');
  return node;
}
