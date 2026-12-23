// What a session keeps while only characters change is what a fresh session reads.

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import type { TreeDocOp } from '@docx-editor.dev/core/store';
import { openTreeSession, type TreeDocxSession } from '../index.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const PACKAGE = 'http://schemas.openxmlformats.org/package/2006';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

const run = (text: string, properties = '') =>
  `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string) => `<w:p>${content}</w:p>`;
const FACES =
  '<w:rFonts w:ascii="Latin Face" w:hAnsi="Accent Face" w:eastAsia="Eastern Face"/>';
const BODY =
  paragraph(run('Plain text')) +
  paragraph(run('Named faces', FACES)) +
  `<w:tbl><w:tblGrid><w:gridCol w:w="2000"/></w:tblGrid><w:tr><w:tc>${paragraph(run('In a cell'))}</w:tc></w:tr></w:tbl>` +
  `<w:sdt><w:sdtPr/><w:sdtContent>${paragraph(run('In a control'))}</w:sdtContent></w:sdt>`;

const docx = (body: string): Uint8Array =>
  zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${PACKAGE}/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${PACKAGE}/relationships"><Relationship Id="rId1" Type="${OFFICE}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`
    ),
  });

function open(bytes: Uint8Array): TreeDocxSession {
  const opened = openTreeSession(bytes);
  if (!opened.ok) throw new Error(opened.reason);
  return opened.session;
}

const reads = (session: TreeDocxSession) => ({
  rendered: session.renderedFontFamilies(),
  declared: session.documentFonts(),
  symbols: session.symbolFontFamilies(),
  review: session.hasReviewContent(),
});

describe('the structure revision', () => {
  const edits: readonly (readonly [string, (id: string, length: number) => TreeDocOp, 'stands' | 'moves'])[] = [
    ['a letter', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: 'x' }), 'stands'],
    ['a letter with an accent', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: 'č' }), 'stands'],
    ['an eastern letter', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: '漢' }), 'stands'],
    ['a deleted letter', (paragraphId) => ({ op: 'deleteText', paragraphId, start: 1, end: 2 }), 'stands'],
    ['the whole text deleted', (paragraphId, end) => ({ op: 'deleteText', paragraphId, start: 0, end }), 'moves'],
    ['a new paragraph', (paragraphId) => ({ op: 'splitParagraph', paragraphId, offset: 4 }), 'moves'],
    [
      'bold letters',
      (paragraphId) => ({
        op: 'setRunProperties',
        paragraphId,
        start: 2,
        end: 5,
        properties: [{ localName: 'b' }],
      }),
      'moves',
    ],
  ];
  for (const [name, edit, expected] of edits)
    test(`${name}: ${expected}`, () => {
      for (const place of [0, 1, 2, 3]) {
        const session = open(docx(BODY));
        reads(session);
        const before = session.structureRevision();
        const length = session.bodyText().split('\n')[place]!.length;
        const { committed } = session.applyTreeOps([edit(session.paragraphIds()[place]!, length)]);
        expect(committed).toBe(true);
        expect(session.structureRevision() === before ? 'stands' : 'moves').toBe(expected);
        expect(reads(session)).toEqual(reads(open(session.save())));
        const kept = session.structureRevision();
        session.undo();
        expect(session.structureRevision() === kept ? 'stands' : 'moves').toBe(expected);
        expect(reads(session)).toEqual(reads(open(session.save())));
      }
    });
});
