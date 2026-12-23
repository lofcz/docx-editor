// Footers sized by the number of pages: the rooms and pages of the old driver, also after edits.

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
import { flowBlocks } from '../fill/__tests__/box-source.ts';
import { pageFiller } from '../fill/fill-page.ts';
import { PageCountFlow, type CountedStory } from '../page-count-flow.ts';
import { PageEnvironments } from '../page-environment.ts';
import type { FlowBlock, FlowFacts } from '../page-filler.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const rules = { compatibilityMode: 15, spacesAddUp: false, markFollowsPageBreak: false };

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const field = (code: string) =>
  `<w:fldSimple w:instr="${code}"><w:r><w:t>2</w:t></w:r></w:fldSimple>`;

/** One digit less than the line holds, so that a longer count or number takes a second line. */
function furnitureWith(codes: string, letters: number): PageFurniture {
  const part = load(
    `<w:ftr xmlns:w="${W}"><w:p><w:r><w:t>${'A'.repeat(letters)}</w:t></w:r>${codes}</w:p></w:ftr>`,
    '/word/footer1.xml'
  );
  return {
    titlePage: false,
    evenAndOddHeaders: false,
    headers: new Map(),
    footers: new Map([['default', layoutHeaderFooterStory(part, 400, measurer, 'page-count')]]),
  };
}

const document = (paragraphs: number) =>
  load(
    `<w:document xmlns:w="${W}"><w:body>${Array.from({ length: paragraphs }, (_, at) => `<w:p><w:r><w:t>Line ${at}</w:t></w:r></w:p>`).join('')}<w:sectPr><w:pgSz w:w="9600" w:h="4000"/><w:pgMar w:top="720" w:bottom="720" w:left="720" w:right="720" w:footer="360"/></w:sectPr></w:body></w:document>`,
    '/word/document.xml'
  );

function versionOf(paragraphs: number, furniture: PageFurniture) {
  const part = document(paragraphs);
  const session = createLayoutSession();
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    session,
    compatibilityMode: 15,
    sectionFurniture: [furniture],
    comparedDriver: true,
  });
  const { properties } = enumerateDocumentSections(part)[0]!;
  const environments = new PageEnvironments(
    new Map([
      [
        'section',
        {
          id: 'section',
          properties,
          geometry: geometryOfSection(properties),
          furniture,
          notesRestart: 'continuous',
        },
      ],
    ]),
    new Map(),
    false
  );
  return {
    blocks: flowBlocks(session, rules),
    environments,
    old: layout.pages.map(({ fragments, contentBox }) => [
      fragments.length,
      Math.round(contentBox.height * 1000) / 1000,
    ]),
  };
}

function storyOf(blocks: readonly FlowBlock[], environments: PageEnvironments): CountedStory {
  const facts = {
    section: () => ({
      columns: [{ x: 0, width: 408 }],
      separator: false,
      left: 36,
      sharesSheet: false,
      balances: false,
    }),
  } as Partial<FlowFacts> as FlowFacts;
  return (pageCount) => {
    const sized = pageCount === undefined ? environments : environments.counted(pageCount);
    return {
      blocks,
      facts,
      sizedByNumber: sized.sizedByNumber,
      environmentOf: (section, counts, opens) => sized.of(section, counts, opens),
    };
  };
}

function shownBy(flow: PageCountFlow, environments: PageEnvironments) {
  const sized = flow.pageCount === undefined ? environments : environments.counted(flow.pageCount);
  return flow.pages().map(({ content }, index) => {
    const { geometry, headerBottom, footerTop } = sized.of(
      'section',
      { number: index + 1, sequence: index + 1, index },
      index === 0
    );
    const { top, bottom } = geometry.margin;
    const height = geometry.height - top - bottom - headerBottom - footerTop;
    return [content.placed.length, Math.round(height * 1000) / 1000];
  });
}

const FOOTERS = {
  count: furnitureWith(field('NUMPAGES'), 72),
  'number and count': furnitureWith(field('PAGE') + field('NUMPAGES'), 71),
};

for (const [name, furniture] of Object.entries(FOOTERS))
  test(`a footer with the ${name} has the room of the old driver`, () => {
    let flow: PageCountFlow | undefined;
    // One document that grows over ten pages and goes back.
    for (const paragraphs of [20, 80, 84, 88, 90, 92, 96, 100, 110, 120, 92, 88, 84, 20]) {
      const { blocks, environments, old } = versionOf(paragraphs, furniture);
      expect(environments.sizedByCount).toBe(true);
      const story = storyOf(blocks, environments);
      const fresh = new PageCountFlow(story, pageFiller(rules));
      if (flow) flow.follow(story);
      else flow = new PageCountFlow(story, pageFiller(rules));
      for (const one of [fresh, flow]) {
        while (one.step() >= 0);
        expect(one.settled).toBe(true);
        expect({ paragraphs, pages: shownBy(one, environments) }).toEqual({
          paragraphs,
          pages: old,
        });
      }
    }
  }, 60_000);
