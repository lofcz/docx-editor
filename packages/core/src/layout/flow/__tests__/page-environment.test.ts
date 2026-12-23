// A page's place alone gives the sheet, the room and the header and footer that the page shows.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  geometryOfSection,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
} from '../../index.ts';
import type { PageFurniture } from '../../semantic-layout.ts';
import type { PageRecord } from '../../semantic-records.ts';
import { randomFrom } from './toy-story.ts';
import { environmentOf, sectionStart, sheetOf, type PageSection } from '../page-environment.ts';
import { storedPages } from './stored-pages.ts';

const stored = storedPages(import.meta.dir, 'page-environment');
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string): OoxmlPart {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const field = (code: string) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>1</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;

function furnitureStory(kind: 'hdr' | 'ftr', name: string, lines: number, width: number) {
  const content = Array.from(
    { length: lines },
    (_, at) =>
      `<w:p>${text(`${name} ${at} `)}${at === 0 ? field('PAGE') + text(' of ') + field('NUMPAGES') + text(' in ') + field('SECTIONPAGES') : ''}</w:p>`
  ).join('');
  const part = load(`<w:${kind} xmlns:w="${W}">${content}</w:${kind}>`, `/word/${name}.xml`);
  return layoutHeaderFooterStory(part, width, measurer, 'test');
}

interface Built {
  readonly part: OoxmlPart;
  readonly furniture: readonly PageFurniture[];
  readonly evenAndOddHeaders: boolean;
}

function document(seed: number): Built {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const evenAndOddHeaders = share(50);
  const sections = 1 + random(4);
  const furniture: PageFurniture[] = [];
  let body = '';
  for (let section = 0; section < sections; section += 1) {
    const [left, right, gutter] = [200 + random(3) * 100, 200 + random(3) * 100, random(2) * 60];
    const type = ['', 'nextPage', 'oddPage', 'evenPage'][random(4)]!;
    const titlePage = share(40);
    const width = (6000 - left - right - gutter) / 20;
    const variants = ['default', 'first', 'even'] as const;
    const stories = (kind: 'hdr' | 'ftr') =>
      new Map(
        variants
          .filter(() => share(70))
          .map((variant) => [
            variant,
            furnitureStory(kind, `${kind}${section}${variant}`, 1 + random(3), width),
          ])
      );
    furniture.push({
      titlePage,
      evenAndOddHeaders,
      headers: stories('hdr'),
      footers: stories('ftr'),
    });
    const sectPr = `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="6000" w:h="${3600 + random(3) * 200}"/><w:pgMar w:top="${share(15) ? -300 : 300}" w:right="${right}" w:bottom="300" w:left="${left}" w:header="100" w:footer="100" w:gutter="${gutter}"/>${share(30) ? `<w:pgBorders w:display="${share(50) ? 'firstPage' : 'notFirstPage'}"><w:top w:val="single" w:sz="8" w:space="4"/></w:pgBorders>` : ''}${share(30) ? `<w:pgNumType w:start="${random(9)}"/>` : ''}${titlePage ? '<w:titlePg/>' : ''}</w:sectPr>`;
    const count = 1 + random(24);
    for (let at = 0; at < count; at += 1) {
      const ends = at === count - 1 && section < sections - 1;
      body += `<w:p>${ends ? `<w:pPr>${sectPr}</w:pPr>` : ''}${text(`line ${section} ${at}`)}</w:p>`;
    }
    if (section === sections - 1) body += sectPr;
  }
  return {
    part: load(
      `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
      '/word/document.xml'
    ),
    furniture,
    evenAndOddHeaders,
  };
}

/** The parts of a sheet that a page has from its place, with the corner at the origin. */
const sheetOfRecord = ({ box, contentBox, pageBorders, header, footer }: PageRecord) => {
  const up = <Placed extends { box: { y: number } }>(story: Placed | undefined) =>
    story && { ...story, box: { ...story.box, y: story.box.y - box.y } };
  return {
    box: { ...box, y: 0 },
    contentBox: { ...contentBox, y: contentBox.y - box.y },
    pageBorders,
    header: up(header),
    footer: up(footer),
  };
};
/** A sheet as a reader sees it: its room, its borders, and its header and footer with their text. */
const shown = ({ box, contentBox, pageBorders, header, footer }: ReturnType<typeof sheetOf>) => [
  box.height,
  contentBox,
  pageBorders ?? null,
  ...[header, footer].map(
    (story) =>
      story && [
        story.part?.name,
        story.box,
        story.fragments.map((part) =>
          part.kind === 'paragraph'
            ? part.lines.map(({ spans }) => spans.map(({ text }) => text).join(''))
            : part.id
        ),
      ]
  ),
];
/** Plain data, without the drift of adding the place on the stack and taking it away. */
const plain = (value: unknown): unknown =>
  JSON.parse(
    JSON.stringify(value, (_, part: unknown) =>
      typeof part === 'number' ? Math.round(part * 1e6) / 1e6 : part
    )
  );

test('a place gives the sheet of its page, for random sections and headers', () => {
  let blanks = 0;
  for (let seed = 1; seed <= 40; seed += 1) {
    const { part, furniture, evenAndOddHeaders } = document(seed);
    const marginSettings = { evenAndOddHeaders, mirrorMargins: seed % 3 === 0 };
    const layout = layoutSemanticDocument(part, 1, {
      measurer,
      sectionFurniture: furniture,
      evenAndOddHeaders,
      pageMarginSettings: marginSettings,
    });
    const sheets: unknown[] = [];
    const sections: PageSection[] = enumerateDocumentSections(part).map((section, at) => ({
      id: `s${at}`,
      properties: section.properties,
      geometry: geometryOfSection(section.properties, marginSettings),
      furniture: furniture[at]!,
      notesRestart: 'continuous',
    }));
    const facing = evenAndOddHeaders || marginSettings.mirrorMargins;
    let [at, number, sequence] = [-1, 1, 1];
    for (const [index, page] of layout.pages.entries()) {
      const source = page.pageFieldSource;
      const line = page.fragments[0];
      const words =
        line?.kind === 'paragraph' ? line.lines[0]!.spans.map(({ text }) => text).join('') : '';
      const own = page.parityBlank ? at + 1 : Number(/^line (\d+)/.exec(words)![1]);
      const firstOfSection = own !== at;
      if (firstOfSection) {
        const before = layout.pages[index - 1]?.parityBlank === true;
        const above = index - (before ? 1 : 0);
        const needs = sectionStart(
          sections[own]!,
          { number, sequence, index: above },
          facing
        ).needsBlank;
        expect({ seed, index, blank: page.parityBlank ? true : before }).toEqual({
          seed,
          index,
          blank: needs,
        });
        if (page.parityBlank) {
          sheets.push('blank');
          blanks += 1;
          continue;
        }
        const restart = sections[own]!.properties.pageNumbering?.start;
        number = restart ?? number + (before ? 1 : 0);
        sequence = restart ?? sequence + (before ? 1 : 0);
        at = own;
      }
      const place = { section: sections[own]!, number, firstOfSection };
      const sheet = sheetOf(place, {
        pageNumber: number,
        pageCount: layout.pages.length,
        sectionPageCount: source?.sectionPageCount ?? layout.pages.length,
        sheetNumber: index + 1,
      });
      sheets.push(shown(sheet));
      expect({ seed, index, ...(plain(sheet) as object) }).toEqual({
        seed,
        index,
        ...(plain(sheetOfRecord(page)) as object),
      });
      const { geometry, headerBottom, footerTop } = environmentOf(place);
      expect(geometry.margin.top + headerBottom).toBeCloseTo(page.contentBox.y - page.box.y, 9);
      expect(
        geometry.height - geometry.margin.top - headerBottom - geometry.margin.bottom - footerTop
      ).toBeCloseTo(page.contentBox.height, 9);
      number += 1;
      sequence += 1;
    }
    stored.expect(seed, sheets);
  }
  expect(blanks).toBeGreaterThan(3);
}, 60_000);
