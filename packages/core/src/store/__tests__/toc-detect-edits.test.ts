// An edit beside a table of contents (17.16.5.68) keeps what was found. An edit that can change a
// table of contents finds them again.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement, type OoxmlPart } from '../package/index.ts';
import { detectBodyTocs } from '../package/toc-detect.ts';
import { applyTreeOp, type TreeOp } from '../store/tree-ops.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (content: string) => `<w:p>${content}</w:p>`;
const text = (value: string) => `<w:r><w:t>${value}</w:t></w:r>`;
const char = (type: string) => `<w:r><w:fldChar w:fldCharType="${type}"/></w:r>`;
const code = (value: string) => `<w:r><w:instrText> ${value} </w:instrText></w:r>`;
const pageOf = (mark: string) =>
  char('begin') + code(`PAGEREF ${mark}`) + char('separate') + text('7') + char('end');

/** 0 title, 1 begin, 2 and 3 rows, 4 end, then text; paragraph 6 holds a page reference. */
const BODY = [
  p(text('Title')),
  p(char('begin') + code('TOC \\o "1-2"') + char('separate') + text('Row one')),
  p(text('Row two ') + pageOf('_a')),
  p(text('Row three ') + pageOf('_b')),
  p(char('end')),
  p(text('First text')),
  p(text('See page ') + pageOf('_c')),
  ...Array.from({ length: 90 }, (_, at) => p(text(`Text ${at}`))),
].join('');

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const paragraphs = (part: OoxmlPart) => (part.root.children[0] as OoxmlElement).children;
const idOf = (part: OoxmlPart, at: number) => paragraphs(part)[at]!.id;

function edited(part: OoxmlPart, op: TreeOp): OoxmlPart {
  const result = applyTreeOp(part, op);
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

/** What is found, with places for ids, so that it compares with a document read anew. */
function found(part: OoxmlPart) {
  const at = new Map(paragraphs(part).map(({ id }, index) => [id, index]));
  return detectBodyTocs(part).map((toc) => ({
    begin: at.get(toc.beginParagraphId),
    end: at.get(toc.endParagraphId),
    rows: toc.resultParagraphIds.map((id) => at.get(id)),
  }));
}

test('text after a table of contents comes, goes and changes without a new search', () => {
  let part = load(BODY);
  const first = detectBodyTocs(part);
  expect(found(part)).toEqual([{ begin: 1, end: 4, rows: [1, 2, 3] }]);
  const steps: ((part: OoxmlPart) => TreeOp)[] = [
    (now) => ({ op: 'splitParagraph', paragraphId: idOf(now, 40), offset: 2 }),
    (now) => ({ op: 'joinParagraphs', firstId: idOf(now, 40), secondId: idOf(now, 41) }),
    // The first paragraph after the end, one with a page reference, and a row that stays a row.
    (now) => ({ op: 'splitParagraph', paragraphId: idOf(now, 5), offset: 5 }),
    (now) => ({ op: 'splitParagraph', paragraphId: idOf(now, 7), offset: 3 }),
    (now) => ({ op: 'insertText', paragraphId: idOf(now, 2), offset: 0, text: 'x' }),
  ];
  for (const step of steps) {
    part = edited(part, step(part));
    expect(detectBodyTocs(part)).toBe(first);
    expect(found(part)).toEqual([{ begin: 1, end: 4, rows: [1, 2, 3] }]);
  }
});

test('a row that comes or goes, and a text before the table, is in the answer', () => {
  const part = load(BODY);
  detectBodyTocs(part);
  const more = edited(part, { op: 'splitParagraph', paragraphId: idOf(part, 2), offset: 3 });
  expect(found(more)).toEqual([{ begin: 1, end: 5, rows: [1, 2, 3, 4] }]);
  const less = edited(more, {
    op: 'joinParagraphs',
    firstId: idOf(more, 2),
    secondId: idOf(more, 3),
  });
  expect(found(less)).toEqual([{ begin: 1, end: 4, rows: [1, 2, 3] }]);
  const above = edited(less, { op: 'splitParagraph', paragraphId: idOf(less, 0), offset: 2 });
  expect(found(above)).toEqual([{ begin: 2, end: 5, rows: [2, 3, 4] }]);
});
