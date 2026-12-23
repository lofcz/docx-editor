// What a session keeps while only characters change is what a fresh session reads.

import { describe, expect, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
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
  /** With the edit: whether the structure stands, and whether the runs do. */
  const edits: readonly (readonly [
    string,
    (id: string, length: number) => TreeDocOp,
    'stands' | 'moves',
    ('stands' | 'moves')?,
  ])[] = [
    ['a letter', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: 'x' }), 'stands'],
    ['a letter with an accent', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: 'č' }), 'stands'],
    ['an eastern letter', (paragraphId) => ({ op: 'insertText', paragraphId, offset: 3, text: '漢' }), 'stands'],
    ['a deleted letter', (paragraphId) => ({ op: 'deleteText', paragraphId, start: 1, end: 2 }), 'stands'],
    ['the whole text deleted', (paragraphId, end) => ({ op: 'deleteText', paragraphId, start: 0, end }), 'stands', 'moves'],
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
  for (const [name, edit, expected, runs = expected] of edits)
    test(`${name}: ${expected}`, () => {
      for (const place of [0, 1, 2, 3]) {
        const session = open(docx(BODY));
        reads(session);
        const before = session.structureRevision();
        const beforeRuns = session.runRevision();
        const length = session.bodyText().split('\n')[place]!.length;
        const { committed } = session.applyTreeOps([edit(session.paragraphIds()[place]!, length)]);
        expect(committed).toBe(true);
        expect(session.structureRevision() === before ? 'stands' : 'moves').toBe(expected);
        expect(session.runRevision() === beforeRuns ? 'stands' : 'moves').toBe(runs);
        expect(reads(session)).toEqual(reads(open(session.save())));
        const kept = session.structureRevision();
        session.undo();
        expect(session.structureRevision() === kept ? 'stands' : 'moves').toBe(expected);
        expect(reads(session)).toEqual(reads(open(session.save())));
      }
    });
});

describe('the first letter of an empty paragraph', () => {
  const typed = (mark: string, op: Partial<TreeDocOp> = {}) => {
    const session = open(docx(BODY + paragraph(mark)));
    reads(session);
    const before = [session.structureRevision(), session.runRevision()];
    const paragraphId = session.paragraphIds().at(-1)!;
    const edit = { op: 'insertText', paragraphId, offset: 0, text: 'x', ...op } as TreeDocOp;
    expect(session.applyTreeOps([edit]).committed).toBe(true);
    expect(reads(session)).toEqual(reads(open(session.save())));
    return [session.structureRevision() === before[0], session.runRevision() === before[1]];
  };
  test('makes a run and leaves the structure', () => {
    expect(typed('')).toEqual([true, false]);
  });
  test('is read with the font of its mark', () => {
    expect(typed(`<w:pPr><w:rPr>${FACES.replaceAll('Face', 'Other')}</w:rPr></w:pPr>`)).toEqual([
      true,
      false,
    ]);
  });
  test('changes the structure as a tracked change', () => {
    const suggestion = { author: 'A', date: '2026-01-01T00:00:00Z' };
    expect(typed('', { revision: suggestion } as Partial<TreeDocOp>)).toEqual([false, false]);
  });
});

test('a paragraph inherits the runs of the style that it names now', () => {
  const style = (id: string, face: string) =>
    `<w:style w:type="paragraph" w:styleId="${id}"><w:rPr><w:rFonts w:ascii="${face}"/></w:rPr></w:style>`;
  const named = (id: string, text: string) =>
    paragraph(`<w:pPr><w:pStyle w:val="${id}"/></w:pPr>${run(text)}`);
  const parts = unzipSync(docx(named('One', 'First') + paragraph(run('Second'))));
  const session = open(
    zipSync({
      ...parts,
      '[Content_Types].xml': strToU8(
        strFromU8(parts['[Content_Types].xml']!).replace(
          '</Types>',
          '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/></Types>'
        )
      ),
      'word/styles.xml': strToU8(
        `<w:styles xmlns:w="${W}">${style('One', 'Face One')}${style('Two', 'Face Two')}</w:styles>`
      ),
    })
  );
  const faces = () =>
    session.paragraphIds().map((id) => session.effectiveRunDefaults(id).fontFamily);
  const plain = faces()[1];
  expect(faces()).toEqual(['Face One', plain]);
  const [paragraphId] = session.paragraphIds();
  session.applyTreeOps([{ op: 'splitParagraph', paragraphId: paragraphId!, offset: 2 }]);
  expect(faces()).toEqual(['Face One', 'Face One', plain]);
  const properties = [{ localName: 'pStyle', attributes: { val: 'Two' } }];
  session.applyTreeOps([
    { op: 'setParagraphProperties', paragraphId: paragraphId!, properties },
  ]);
  expect(faces()).toEqual(['Face Two', 'Face One', plain]);
  expect(session.effectiveRunDefaults('no such paragraph').fontFamily).toBe(plain);
});

describe('the headers of the sections', () => {
  const HEADER = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/header';
  const section = (id: string, title = '') =>
    `<w:sectPr><w:headerReference w:type="default" r:id="${id}"/>${title}</w:sectPr>`;
  const twoSections = (): Uint8Array => {
    const parts = unzipSync(
      docx(
        paragraph(run('First section')) +
          paragraph(`<w:pPr>${section('rId1', '<w:titlePg/>')}</w:pPr>${run('Its last')}`) +
          paragraph(run('Second section')) +
          section('rId2')
      )
    );
    const header = (text: string) =>
      strToU8(`<w:hdr xmlns:w="${W}">${paragraph(run(text))}</w:hdr>`);
    return zipSync({
      ...parts,
      'word/document.xml': strToU8(
        strFromU8(parts['word/document.xml']!).replace(
          '<w:document ',
          () =>
            '<w:document xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" '
        )
      ),
      'word/header1.xml': header('One'),
      'word/header2.xml': header('Two'),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${PACKAGE}/relationships">` +
          [1, 2]
            .map((at) => `<Relationship Id="rId${at}" Type="${HEADER}" Target="header${at}.xml"/>`)
            .join('') +
          '</Relationships>'
      ),
    });
  };
  const shown = (session: TreeDocxSession) =>
    session.headerFooterPartsBySection().map(({ headers, titlePage }) => ({
      headers: [...headers].map(([variant, part]) => [variant, part.name]),
      titlePage,
    }));

  const edits: readonly (readonly [string, (ids: readonly string[]) => TreeDocOp, number])[] = [
    ['a letter', ([id]) => ({ op: 'insertText', paragraphId: id!, offset: 2, text: 'x' }), 2],
    ['an Enter', ([id]) => ({ op: 'splitParagraph', paragraphId: id!, offset: 5 }), 2],
    ['an Enter in the last paragraph', ([, id]) => ({ op: 'splitParagraph', paragraphId: id!, offset: 3 }), 2],
    ['a join', ([firstId, secondId]) => ({ op: 'joinParagraphs', firstId: firstId!, secondId: secondId! }), 2],
    ['a join over the end of a section', ([, firstId, secondId]) => ({ op: 'joinParagraphs', firstId: firstId!, secondId: secondId! }), 1],
  ];
  for (const [name, edit, sections] of edits)
    test(`after ${name} they are those of the saved file`, () => {
      const session = open(twoSections());
      expect(shown(session)).toHaveLength(2);
      expect(session.applyTreeOps([edit(session.paragraphIds())]).committed).toBe(true);
      expect(shown(session)).toHaveLength(sections);
      expect(shown(session)).toEqual(shown(open(session.save())));
      session.undo();
      expect(shown(session)).toEqual(shown(open(session.save())));
    });
});
