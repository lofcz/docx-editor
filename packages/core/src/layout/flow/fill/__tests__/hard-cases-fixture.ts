// The five cases that make pagination search, each in a small document where it really happens,
// and an outline of pages that names what stands where.
//
// A page of the fixture holds 20 lines of 14 pt, and a full line holds three words.

import { strToU8, zipSync } from 'fflate';
import { openDocumentForExport } from '../../../../export/export-session.ts';
import type { BlockFragmentRecord, PageRecord } from '../../../semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

/** 240 by 280 pt of text, without header and footer. */
const PAGE =
  '<w:pgSz w:w="5200" w:h="6000"/>' +
  '<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" w:header="0" w:footer="0"/>';
const EXACT = '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>';

/** `count` words of nine letters. */
const words = (name: string, count: number): string =>
  Array.from(
    { length: count },
    (_, at) => `${name}${String(at).padStart(9 - name.length, '0')}`
  ).join(' ');

interface ParagraphOptions {
  readonly lines?: number;
  readonly properties?: string;
  readonly note?: number;
}
const paragraph = (
  name: string,
  { lines = 1, properties = '', note }: ParagraphOptions = {}
): string =>
  `<w:p><w:pPr>${properties}<w:widowControl w:val="0"/>${EXACT}</w:pPr><w:r><w:t>${words(name, lines * 3)}</w:t></w:r>` +
  (note === undefined ? '' : `<w:r><w:footnoteReference w:id="${note}"/></w:r>`) +
  '</w:p>';
const section = (inside: string): string => `<w:sectPr>${inside}</w:sectPr>`;

const table = (name: string, rows: number, properties: string): string =>
  `<w:tbl><w:tblPr>${properties}<w:tblW w:w="1600" w:type="dxa"/><w:tblLayout w:type="fixed"/>` +
  '<w:tblCellMar><w:left w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid>' +
  Array.from(
    { length: rows },
    (_, row) =>
      '<w:tr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr>' +
      `<w:p><w:pPr>${EXACT}</w:pPr><w:r><w:t>${name}${row}</w:t></w:r></w:p></w:tc></w:tr>`
  ).join('') +
  '</w:tbl>';

function document(body: string, notes: readonly number[] = [], last = PAGE): Uint8Array {
  const special = (type: string, id: number) =>
    `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:pPr>${EXACT}</w:pPr><w:r><w:${type}/></w:r></w:p></w:footnote>`;
  const stories = notes.map(
    (lines, at) => `<w:footnote w:id="${at + 2}">${paragraph('n', { lines })}</w:footnote>`
  );
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="r1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="r1" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${body}${section(last)}</w:body></w:document>`
    ),
    'word/footnotes.xml': strToU8(
      `<w:footnotes xmlns:w="${W}">${special('separator', 0)}${special('continuationSeparator', 1)}${stories.join('')}</w:footnotes>`
    ),
  });
}

const run = (from: string, count: number, properties = '') =>
  Array.from({ length: count }, (_, at) => paragraph(`${from}${at}x`, { properties })).join('');

export const HARD_CASES = {
  /** Two columns (`w:cols`, CT_Columns, ECMA-376 Part 1, 17.6.4) that a continuous section closes. */
  balanced: () =>
    document(
      paragraph('a', { lines: 4 }) +
        paragraph('b', { properties: section(PAGE) }) +
        run('c', 5) +
        paragraph('d', {
          properties: section(
            `<w:type w:val="continuous"/>${PAGE}<w:cols w:num="2" w:space="200"/>`
          ),
        }) +
        paragraph('e', { lines: 3 }),
      [],
      `<w:type w:val="continuous"/>${PAGE}`
    ),
  /** A floating table (`w:tblpPr`, CT_TblPPr, 17.4.57) of 30 rows beside text, on pages of 20. */
  floatOverPages: () =>
    document(
      paragraph('a', { lines: 6 }) +
        table(
          't',
          30,
          '<w:tblpPr w:leftFromText="100" w:rightFromText="100" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="1"/>'
        ) +
        paragraph('b', { lines: 40 })
    ),
  /** 30 paragraphs that keep with the next one (`w:keepNext`, CT_OnOff, 17.3.1.15), on pages of 20. */
  keepChain: () =>
    document(
      paragraph('a', { lines: 5 }) + run('k', 30, '<w:keepNext/>') + paragraph('z', { lines: 3 })
    ),
  /** A footnote (`w:footnoteReference`, CT_FtnEdnRef, 17.11.14) of 45 lines, on pages of 20. */
  longNote: () =>
    document(
      paragraph('a', { lines: 4 }) +
        paragraph('b', { lines: 2, note: 2 }) +
        paragraph('c', { lines: 60 }),
      [45]
    ),
  /** A text-anchored table raised by `w:tblpY` over the six lines before its anchor. */
  raisedAnchor: () =>
    document(
      paragraph('a', { lines: 10 }) +
        table(
          't',
          4,
          '<w:tblpPr w:leftFromText="100" w:rightFromText="100" w:vertAnchor="text" w:horzAnchor="margin" w:tblpX="0" w:tblpY="-1680"/>'
        ) +
        paragraph('b', { lines: 20 })
    ),
} as const;

const place = (value: number) => Math.round(value * 10) / 10;

function outlineOf(fragment: BlockFragmentRecord): string {
  const at = `@${place(fragment.box.x)},${place(fragment.box.y)}`;
  if (fragment.kind === 'table')
    return `table rows ${fragment.rows
      .map((row) => row.rowIndex)
      .join('-')
      .replace(/-.*-/, '..')} ${at}`;
  const [first, last] = [fragment.lines[0], fragment.lines.at(-1)];
  const name =
    first?.spans[0]?.text
      .trim()
      .split(' ')[0]
      ?.replace(/x?0*\d*$/, '') ?? '';
  return `${name} ${fragment.lines.length} lines from ${fragment.range.start} ${at} to ${place((last?.box.y ?? 0) + (last?.box.height ?? 0))}`;
}

/** What each page holds, in words. */
export const pageOutline = (page: PageRecord): string[] => [
  ...page.fragments.map(outlineOf),
  ...(page.footnotes?.notes ?? []).map(
    (note) => `note ${note.continuation ? 'goes on' : 'opens'}, ${place(note.box.height)} pt`
  ),
];

export async function layoutPages(bytes: Uint8Array): Promise<readonly PageRecord[]> {
  const opened = openDocumentForExport(bytes);
  if (!opened.ok) throw new Error(`The document did not open: ${String(opened.reason)}`);
  try {
    return (await opened.session.layout()).pages;
  } finally {
    opened.session.dispose();
  }
}
