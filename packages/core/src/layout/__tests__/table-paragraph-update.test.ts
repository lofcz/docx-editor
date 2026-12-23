// A paragraph of a cell that is placed alone gives the pages of a fresh layout.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { randomFrom } from '../flow/__tests__/toy-story.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
  type SemanticLayout,
} from '../index.ts';
import { KeptPages } from '../kept-pages.ts';
import { buildNumberingIndex } from '../numbering-index.ts';
import { cellParagraphUpdateTestRecorder } from '../table-paragraph-update.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const geometry = {
  width: 320,
  height: 200,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};

function read(xml: string, name: string): OoxmlPart {
  const result = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}

const numberingIndex = buildNumberingIndex(
  read(
    `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="1"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="400" w:hanging="300"/></w:pPr></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="1"/></w:num></w:numbering>`,
    '/word/numbering.xml'
  ).root
);

type Random = ReturnType<typeof randomFrom>;

const words = (count: number) => 'some words here '.repeat(count);
const PROPERTIES = [
  '',
  '<w:jc w:val="center"/>',
  '<w:jc w:val="both"/>',
  '<w:spacing w:before="120" w:after="160"/>',
  '<w:spacing w:line="360" w:lineRule="auto"/>',
  '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
  '<w:pBdr><w:top w:val="single" w:sz="8" w:space="2"/><w:bottom w:val="single" w:sz="8" w:space="2"/></w:pBdr><w:shd w:val="clear" w:fill="EEEEEE"/>',
];

function table(random: Random): string {
  const align = ['top', 'center', 'bottom'];
  const heights = [
    '',
    '',
    '<w:trHeight w:val="900" w:hRule="atLeast"/>',
    '<w:trHeight w:val="800" w:hRule="exact"/>',
    '<w:cantSplit/>',
  ];
  const cell = (merge: string) => {
    const paragraphs = Array.from(
      { length: 1 + random(3) },
      () =>
        `<w:p><w:pPr>${PROPERTIES[random(PROPERTIES.length)]}</w:pPr><w:r>${random(4) ? '' : '<w:rPr><w:b/><w:sz w:val="32"/></w:rPr>'}<w:t xml:space="preserve">${words(1 + random(4))}</w:t></w:r></w:p>`
    );
    return `<w:tc><w:tcPr><w:tcW w:w="2900" w:type="dxa"/>${merge}<w:vAlign w:val="${align[random(3)]}"/></w:tcPr>${paragraphs.join('')}</w:tc>`;
  };
  const merges = random(3) === 0;
  const rows = Array.from({ length: 6 + random(8) }, (_, at) => {
    const merge = !merges || at > 1 ? '' : at === 0 ? '<w:vMerge w:val="restart"/>' : '<w:vMerge/>';
    const first = at === 1 && merges ? `<w:tc><w:tcPr>${merge}</w:tcPr><w:p/></w:tc>` : cell(merge);
    return `<w:tr><w:trPr>${heights[random(heights.length)]}</w:trPr>${first}${cell('')}</w:tr>`;
  });
  const spacing = random(5) ? '' : '<w:tblCellSpacing w:w="40" w:type="dxa"/>';
  return `<w:tbl><w:tblPr><w:tblW w:w="5800" w:type="dxa"/>${spacing}<w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="12"/><w:bottom w:val="double" w:sz="12"/><w:insideH w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2900"/><w:gridCol w:w="2900"/></w:tblGrid>${rows.join('')}</w:tbl>`;
}

function cellParagraphs({ pages }: SemanticLayout): string[] {
  const ids = new Set<string>();
  for (const { fragments } of pages)
    for (const fragment of fragments)
      if (fragment.kind === 'table')
        for (const { cells } of fragment.rows)
          for (const { blocks } of cells)
            for (const block of blocks) if (block.kind === 'paragraph') ids.add(block.paragraphId);
  return [...ids];
}

test('a letter in a cell that moves no line fills no page', () => {
  let [keys, still] = [0, 0];
  for (let seed = 1; seed <= 12; seed += 1) {
    const random = randomFrom(seed + 40);
    const xml = `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>${table(random)}<w:p/></w:body></w:document>`;
    let part = read(xml, '/word/document.xml');
    const session = createLayoutSession();
    const options = { measurer, geometry, numberingIndex, compatibilityMode: seed % 3 ? 15 : 12 };
    let { pages: before } = layoutSemanticDocument(part, 1, { ...options, session });
    const ids = cellParagraphs(layoutSemanticDocument(part, 1, { ...options, session }));
    for (let revision = 2; revision < 20; revision += 1) {
      const paragraphId = ids[random(ids.length)]!;
      const offset = random(4);
      const applied = applyTreeOp(
        part,
        random(3)
          ? { op: 'insertText', paragraphId, offset, text: 'ab '[random(3)]! }
          : { op: 'deleteText', paragraphId, start: offset, end: offset + 1 }
      );
      if (!applied.ok) continue;
      part = applied.part;
      keys += 1;
      const { pages } = layoutSemanticDocument(part, revision, { ...options, session });
      if (session.story!.flow.filled === 0) {
        still += 1;
        // The other pages keep their records, so paint does not look at them.
        expect(pages.filter((page, at) => page !== before[at]).length).toBeLessThan(2);
      }
      before = pages;
      const fresh = layoutSemanticDocument(part, revision, options);
      expect({ seed, revision, pages }).toEqual({ seed, revision, pages: fresh.pages });
    }
  }
  if (process.env['LOG_KEYS']) console.log(still, 'of', keys, 'keys fill no page');
  expect(still).toBeGreaterThan(keys / 3);
}, 60_000);

test('letters in the cells of any table give the pages of a fresh layout', () => {
  const recorder = cellParagraphUpdateTestRecorder();
  const cache = createParagraphLayoutCache<never>({ maxEntries: 2000 });
  let keys = 0;
  for (let seed = 1; seed <= 12; seed += 1) {
    const random = randomFrom(seed);
    const xml = `<w:document xmlns:w="${W}"><w:body><w:p><w:r><w:t>Before</w:t></w:r></w:p>${table(random)}<w:p/></w:body></w:document>`;
    let part = read(xml, '/word/document.xml');
    const session = createLayoutSession();
    const options = { measurer, geometry, numberingIndex, compatibilityMode: seed % 3 ? 15 : 12 };
    const lay = (revision: number, more: object = {}) =>
      layoutSemanticDocument(part, revision, { ...options, ...more });
    let shown = lay(1, { session, cache });
    const kept = new KeptPages();
    const ids = cellParagraphs(shown);
    for (let revision = 2; revision < 20; revision += 1) {
      const paragraphId = ids[random(ids.length)]!;
      const [offset, before] = [random(4), part];
      const applied = applyTreeOp(
        part,
        random(3)
          ? { op: 'insertText', paragraphId, offset, text: 'ab '[random(3)]! }
          : { op: 'deleteText', paragraphId, start: offset, end: offset + 1 }
      );
      if (!applied.ok) continue;
      part = applied.part;
      keys += 1;
      const change = { reservations: undefined, collapse: undefined };
      const update = { ...change, paragraphId, before, after: part, revision };
      const made = kept.update(session, shown, update);
      shown = made?.layout ?? lay(revision, { session, cache });
      expect({ seed, revision, pages: shown.pages }).toEqual({
        seed,
        revision,
        pages: lay(revision).pages,
      });
    }
  }
  console.log({ keys, alone: recorder.updates });
  expect(recorder.updates).toBeGreaterThan(keys / 2);
  recorder.dispose();
}, 60_000);
