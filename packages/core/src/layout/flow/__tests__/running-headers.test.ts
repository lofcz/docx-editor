// Headers with text of their page: the same text, room and pages as the old driver.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  enumerateDocumentSections,
  geometryOfSection,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
} from '../../index.ts';
import type { PageFurniture } from '../../semantic-layout.ts';
import type { HeaderFooterStoryRecord } from '../../semantic-records.ts';
import { buildStyleCascadeTable } from '../../style-cascade.ts';
import { flowBlocks } from '../fill/__tests__/box-source.ts';
import { PageEnvironments } from '../page-environment.ts';
import type { FlowFacts } from '../page-filler.ts';
import { RunningHeaders, type RunningStory } from '../running-headers.ts';
import { storyPages } from './story-pages.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const width = 280;

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const styles = buildStyleCascadeTable(
  load(
    `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="H"><w:name w:val="Title Line"/></w:style><w:style w:type="character" w:styleId="C"><w:name w:val="Term"/></w:style></w:styles>`,
    '/word/styles.xml'
  ).root
);
const text = (value: string, style = '') =>
  `<w:r>${style}<w:t xml:space="preserve">${value}</w:t></w:r>`;
const field = (code: string) => `<w:fldSimple w:instr="${code}">${text('saved')}</w:fldSimple>`;

function header(codes: readonly string[]) {
  const content = codes.map((code) => `<w:p>${field(code)}</w:p>`).join('');
  const part = load(`<w:hdr xmlns:w="${W}">${content}</w:hdr>`, '/word/header1.xml');
  return layoutHeaderFooterStory(
    part,
    width,
    measurer,
    'test',
    undefined,
    styles,
    ...([undefined, undefined, undefined, undefined, undefined, undefined, undefined] as const),
    undefined,
    undefined,
    {}
  );
}

function story(seed: number): string {
  const random = randomFrom(seed);
  const words = (count: number) => 'words of text '.repeat(count);
  return Array.from({ length: 10 + random(50) }, (_, at) => {
    const kind = random(9);
    if (kind === 0)
      return `<w:p><w:pPr><w:pStyle w:val="H"/></w:pPr>${text(`Title ${at} ${'long '.repeat(random(3) * 9)}`)}</w:p>`;
    const term = kind === 1 ? text(`term ${at}`, '<w:rPr><w:rStyle w:val="C"/></w:rPr>') : '';
    return `<w:p>${text(words(1 + random(9)))}${term}${text(words(random(4)))}</w:p>`;
  }).join('');
}

const linesOf = (record: HeaderFooterStoryRecord | undefined) =>
  record?.fragments.map((part) =>
    part.kind === 'paragraph'
      ? part.lines.map((line) => line.spans.map((span) => span.text).join(''))
      : []
  );
const round = (value: number): number => Math.round(value * 1000) / 1000;
const CODES = [
  'STYLEREF &quot;Title Line&quot;',
  'STYLEREF &quot;Title Line&quot; \\l',
  'STYLEREF Term',
];

function bothWays(seed: number) {
  const part = load(
    `<w:document xmlns:w="${W}"><w:body>${story(seed)}<w:sectPr><w:pgSz w:w="6000" w:h="6000"/><w:pgMar w:top="300" w:right="200" w:bottom="300" w:left="200" w:header="100" w:footer="100"/></w:sectPr></w:body></w:document>`,
    '/word/document.xml'
  );
  const furniture: PageFurniture = {
    titlePage: false,
    evenAndOddHeaders: false,
    headers: new Map([['default', header(CODES.slice(0, 1 + (seed % 3)))]]),
    footers: new Map(),
  };
  const session = createLayoutSession();
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    session,
    compatibilityMode: 15,
    styleCascade: styles,
    sectionFurniture: [furniture],
    comparedDriver: true,
  });
  const rules = { compatibilityMode: 15, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks = flowBlocks(session, rules);
  const { properties } = enumerateDocumentSections(part)[0]!;
  const geometry = geometryOfSection(properties);
  const headers = RunningHeaders.of([furniture], styles, {})!;
  const running: RunningStory = {
    blockAt: (position) => blocks[position],
    positionOf: (id) => blocks.findIndex((block) => block.id === id),
  };
  const environments = new PageEnvironments(
    new Map([
      ['section', { id: 'section', properties, geometry, furniture, notesRestart: 'continuous' }],
    ]),
    new Map(),
    false,
    { headers, story: running }
  );
  const facts = {
    section: () => ({
      columns: [{ x: 0, width }],
      separator: false,
      left: 10,
      sharesSheet: false,
      balances: false,
    }),
  } as Partial<FlowFacts> as FlowFacts;
  const pages = storyPages(blocks, facts, rules, (section, counts, opens) =>
    environments.of(section, counts, opens)
  );
  return {
    old: layout.pages.map((page) => ({
      header: linesOf(page.header),
      top: round(page.contentBox.y - page.box.y),
      body: page.fragments.map((own) => [
        own.kind === 'paragraph' ? own.paragraphId : '',
        round(own.box.y),
      ]),
    })),
    pages: pages.map(({ fill, section, counts, opens }, index) => {
      const sheet = environments.sheet(
        section,
        counts,
        opens,
        {
          pageNumber: counts.number,
          pageCount: pages.length,
          sectionPageCount: pages.length,
          sheetNumber: index + 1,
        },
        fill.content
      );
      return {
        header: linesOf(sheet.header),
        top: round(sheet.contentBox.y),
        body: fill.content.placed.map((own) => [own.block, round(own.y)]),
      };
    }),
  };
}

test('headers show the text of their page, and their height decides the page', () => {
  let same = 0;
  for (let seed = 1; seed <= 60; seed += 1) {
    const { old, pages } = bothWays(seed);
    const at = pages.findIndex(
      (page, index) => JSON.stringify(page) !== JSON.stringify(old[index])
    );
    if (at < 0) same += 1;
    // The old driver kept the room of a higher header that the page had in an earlier pass.
    else
      expect({ seed, page: at, less: pages[at]!.top < old[at]!.top }).toEqual({
        seed,
        page: at,
        less: true,
      });
  }
  expect(same).toBeGreaterThan(40);
}, 120_000);
