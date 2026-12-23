// A header with text of its page (`STYLEREF`) over tables that go on over several pages.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
} from '../../index.ts';
import { paragraphFragmentsOfBlocks } from '../../semantic-record-queries.ts';
import { buildStyleCascadeTable } from '../../style-cascade.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const styles = buildStyleCascadeTable(
  load(
    `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="H"><w:name w:val="Title"/></w:style></w:styles>`,
    '/word/styles.xml'
  ).root
);
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (code: string) => `<w:fldSimple w:instr="${code}">${run('none')}</w:fldSimple>`;
const header = layoutHeaderFooterStory(
  load(
    `<w:hdr xmlns:w="${W}"><w:p>${field('STYLEREF Title')}${run('/')}${field('STYLEREF Title \\l')}</w:p></w:hdr>`,
    '/word/header1.xml'
  ),
  280,
  measurer,
  'test',
  undefined,
  styles
);

function documentOf(seed: number): string {
  const random = randomFrom(seed);
  let titles = 0;
  const paragraph = (long = 18): string => {
    const words = (most: number) => run('words of text '.repeat(1 + random(most)));
    if (random(6) > 0) return `<w:p>${words(long)}</w:p>`;
    titles += 1;
    return `<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr>${run(`T${titles}`)}<w:r><w:br/></w:r>${words(4)}</w:p>`;
  };
  const table = (width: number, depth: number): string => {
    const columns = width > 5000 ? 2 + random(2) : 2;
    const size = Math.floor(width / columns);
    const merges = random(2) === 0;
    let above = false;
    const rows = Array.from({ length: 2 + random(depth > 0 ? 3 : 8) }, (_, at) => {
      const goesOn = merges && above && random(3) > 0;
      const starts = merges && !goesOn && random(3) === 0;
      above = goesOn || starts;
      const cells = Array.from({ length: columns }, (_cell, own) => {
        const merge = own > 0 || !above ? '' : `<w:vMerge${starts ? ' w:val="restart"' : ''}/>`;
        const text =
          merge && !starts
            ? '<w:p/>'
            : Array.from({ length: 1 + random(3) }, () => paragraph(depth > 0 ? 3 : 18)).join('');
        const nested = width > 5000 && columns === 2 && random(9) === 0 ? table(size - 220, 1) : '';
        return `<w:tc><w:tcPr><w:tcW w:w="${size}" w:type="dxa"/>${merge}</w:tcPr>${text}${nested}${nested && '<w:p/>'}</w:tc>`;
      });
      const properties = `${at === 0 && random(3) === 0 ? '<w:tblHeader/>' : ''}${random(5) === 0 ? '<w:cantSplit/>' : ''}`;
      return `<w:tr>${properties && `<w:trPr>${properties}</w:trPr>`}${cells.join('')}</w:tr>`;
    });
    return `<w:tbl><w:tblPr><w:tblW w:w="${size * columns}" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${size}"/>`.repeat(columns)}</w:tblGrid>${rows.join('')}</w:tbl>`;
  };
  const columns = random(4) === 0 ? 2 : 1;
  const width = columns === 2 ? 2700 : 5600;
  const body = Array.from({ length: 2 + random(3) }, () => paragraph() + table(width, 0)).join('');
  return `<w:document xmlns:w="${W}"><w:body>${body}<w:p/><w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="600" w:right="200" w:bottom="300" w:left="200" w:header="100" w:footer="100"/><w:cols w:num="${columns}" w:space="200"/></w:sectPr></w:body></w:document>`;
}

/** The headers as the pages say: text on the page, else the last that is over, else the next. */
function titlesOf(pages: readonly ReadonlySet<number>[], page: number): string {
  const shown = [...pages[page]!];
  const until = pages.slice(0, page + 1).flatMap((own) => [...own]);
  const before = until.length > 0 ? Math.max(...until) : undefined;
  const next = Math.min(...pages.slice(page + 1).flatMap((own) => [...own]));
  const other = before ?? next;
  const [first, last] =
    shown.length > 0 ? [Math.min(...shown), Math.max(...shown)] : [other, other];
  return `${first}/${last}`;
}

test('a title in a table counts on the pages that show it', () => {
  let [parted, without] = [0, 0];
  for (let seed = 1; seed <= 40; seed += 1) {
    const part = load(documentOf(seed), '/word/document.xml');
    const { pages } = layoutSemanticDocument(part, 1, {
      measurer,
      compatibilityMode: 15,
      styleCascade: styles,
      sectionFurniture: enumerateDocumentSections(part).map(() => ({
        titlePage: false,
        evenAndOddHeaders: false,
        headers: new Map([['default' as const, header]]),
        footers: new Map(),
      })),
    });
    const names = new Map<string, number>();
    const titles = pages.map(({ fragments }) => {
      const own = paragraphFragmentsOfBlocks(fragments);
      for (const { paragraphId, lines } of own) {
        const name = /^T(\d+)/.exec(lines[0]?.spans.map(({ text }) => text).join('') ?? '');
        if (name) names.set(paragraphId, Number(name[1]));
      }
      return new Set(own.flatMap(({ paragraphId }) => names.get(paragraphId) ?? []));
    });
    const shown = pages.map((page) =>
      paragraphFragmentsOfBlocks(page.header!.fragments)
        .flatMap(({ lines }) => lines.flatMap(({ spans }) => spans.map(({ text }) => text)))
        .join('')
    );
    const expected = pages.map((_, page) =>
      names.size > 0 ? titlesOf(titles, page) : 'none/none'
    );
    const read = shown.map((text) => text.replace(/T(\d+)[^/]*/g, '$1'));
    expect({ seed, headers: read }).toEqual({ seed, headers: expected });
    parted += titles.filter((own, page) =>
      [...own].some((title) => titles[page - 1]?.has(title))
    ).length;
    without += titles.filter((own) => own.size === 0).length;
  }
  expect(parted).toBeGreaterThan(20);
  expect(without).toBeGreaterThan(20);
}, 120_000);
