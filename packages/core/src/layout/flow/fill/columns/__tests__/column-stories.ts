// Stories of sections with columns, filled and laid out by the old driver, as comparable parts.

import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { spaceBeside } from '../../../../boxes/neighbour-spacing.ts';
import type { ParagraphBox } from '../../../../boxes/paragraph-boxes.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../../index.ts';
import type { LayoutSession } from '../../../../layout-session.ts';
import type { SectionPrepass } from '../../../../section-prepass-types.ts';
import { enumerateDocumentSections, geometryOfSection } from '../../../../section-properties.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';
import { endsFlow, type FlowToken } from '../../../flow-token.ts';
import type { BlockCursor, FlowBlock, FlowFacts, SectionFlow } from '../../../page-filler.ts';
import { BlockReader } from '../../block-reader.ts';
import { columnFiller } from '../../fill-column.ts';
import type { FlowRules } from '../../flow-rules.ts';
import { fillRegions, type RegionsFill } from '../regions.ts';
import { sectionFlow } from '../section-flow.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const TEXT_HEIGHT = 200;
const measurer = createFixedMeasurer(6, 14);

function load(body: string) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

interface Story {
  readonly blocks: readonly FlowBlock[];
  readonly flows: ReadonlyMap<string, SectionFlow>;
}

/** The blocks of the sections that a session laid out, with the boxes it used. */
function storyOf(part: ReturnType<typeof load>, session: LayoutSession, rules: FlowRules): Story {
  const sections = enumerateDocumentSections(part).map(({ properties }) => ({
    properties,
    geometry: geometryOfSection(properties),
  }));
  const sessions = sections.length > 1 ? session.multi!.sections : [session];
  const boxes = sessions.flatMap((own, section) => {
    const { prepared } = own.prepass as SectionPrepass;
    return prepared.map((entry, at): readonly [ParagraphBox, number, boolean, boolean] => {
      if (entry.kind !== 'paragraph') throw new Error('Paragraphs only');
      const box = own.boxes!.paragraphs.boxOf(entry);
      return [box, section, at === 0, at === prepared.length - 1];
    });
  });
  return {
    // The old driver reads neighbours inside one section only.
    blocks: boxes.map(([box, section, opensSection, closesSection], at) => ({
      id: box.input.block,
      box,
      space: spaceBeside(
        opensSection ? undefined : boxes[at - 1]?.[0].profile.rules,
        box.profile.rules,
        closesSection ? undefined : boxes[at + 1]?.[0].profile.rules,
        { spacesAddUp: rules.spacesAddUp, opensDocument: at === 0 }
      ),
      section: String(section),
      opensSection,
      closesSection,
    })),
    flows: new Map(
      sections.map((section, at) => [
        String(at),
        sectionFlow(section, sections[at - 1], sections[at + 1]),
      ])
    ),
  };
}

function fillPages({ blocks, flows }: Story, rules: FlowRules): readonly RegionsFill[] {
  const run = columnFiller(rules);
  const unread = (): never => {
    throw new Error('Text in columns asks only for its sections');
  };
  const facts: FlowFacts = {
    section: (section) => flows.get(section)!,
    before: unread,
    anchorOfPositionedTable: unread,
    keepChainHoldsAnchor: unread,
    hostedTables: unread,
    sectionMarkRun: unread,
  };
  const cursorAt = (first: number): BlockCursor => {
    let current = first - 1;
    return {
      before: blocks[current],
      peek: (ahead) => blocks[current + ahead],
      next: () => blocks[(current += 1)],
      facts,
    };
  };
  const pages: RegionsFill[] = [];
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: 0 },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    const first = blocks.findIndex(({ id }) => id === start.at!.block);
    const reader = new BlockReader(cursorAt(first));
    reader.peek(1);
    const sheet = { section: blocks[first]!.section, bottom: TEXT_HEIGHT };
    const page = fillRegions(run, start, reader, sheet, { notes: null, floats: null });
    pages.push(page);
    if (pages.length > blocks.length * 50) throw new Error('The filler makes no progress');
    start = page.end;
  }
  return pages;
}

const round = (value: number): number => Math.round(value * 1000) / 1000;

export function bothWays(body: string, compatibilityMode: number) {
  const part = load(body);
  const session = createLayoutSession();
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    session,
    compatibilityMode,
    comparedDriver: true,
  });
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const story = storyOf(part, session, rules);
  const ends = new Map(
    story.blocks.map(({ id, box: { profile } }) => [
      id,
      profile.kind === 'paragraph' ? profile.lines.offsets.at(-1)! : 0,
    ])
  );
  return {
    old: layout.pages.map(({ fragments }) =>
      fragments.map((fragment) => {
        if (fragment.kind !== 'paragraph') throw new Error('Paragraphs only');
        const { paragraphId, range, box } = fragment;
        return [paragraphId, range.start, range.end, round(box.x), round(box.y)];
      })
    ),
    filled: fillPages(story, rules).map(({ placed, regions }) =>
      placed.map((part, at) => {
        const region = regions.findLast(({ first }) => first <= at)!;
        const x = region.columns[part.column]!.x;
        const end = part.to?.offset ?? ends.get(part.block);
        return [part.block, part.from.offset, end, round(x), round(part.y)];
      })
    ),
  };
}

/** The properties of a section on a page with 200 points of text height. */
export const sectionProperties = (
  type: 'continuous' | 'nextPage',
  { columns = 1, space = 200, left = 200 } = {}
): string =>
  `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="8200" w:h="4400"/>` +
  `<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="${left}" w:header="0" w:footer="0" w:gutter="0"/>` +
  `<w:cols w:num="${columns}" w:space="${space}"/></w:sectPr>`;

/** Sections of paragraphs with one to three columns. The last paragraph of each holds text. */
export function randomStory(seed: number): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const lineBreak = (type: string) => `<w:r><w:br w:type="${type}"/></w:r>`;
  const section = () => {
    const columns = 1 + random(3);
    const left = share(20) ? 400 : 200;
    const type = share(70) ? 'continuous' : 'nextPage';
    return sectionProperties(type, { columns, left, space: 200 + random(2) * 200 });
  };
  const paragraph = (sectPr: string): string => {
    const properties = [
      share(20) ? '<w:keepNext/>' : '',
      share(12) ? '<w:keepLines/>' : '',
      // Alone on a page, such a mark stands in the second column of the old driver (columns.test).
      share(5) && sectPr === '' ? '<w:pageBreakBefore/>' : '',
      share(15) ? '<w:widowControl w:val="0"/>' : '',
      `<w:spacing w:before="${random(4) * 60}" w:after="${random(4) * 80}"/>`,
      sectPr,
    ].join('');
    const words = (count: number) => run('words of text '.repeat(count));
    const cut = share(6) ? lineBreak(share(60) ? 'column' : 'page') + words(2) : '';
    return `<w:p><w:pPr>${properties}</w:pPr>${words(1 + random(12))}${cut}</w:p>`;
  };
  const sections = Array.from({ length: 1 + random(4) }, () =>
    Array.from({ length: 1 + random(9) }, () => paragraph(''))
  );
  return (
    sections
      .map((paragraphs, at) =>
        at + 1 === sections.length
          ? paragraphs.join('')
          : [...paragraphs, paragraph(section())].join('')
      )
      .join('') + section()
  );
}
