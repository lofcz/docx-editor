// Whole documents of sections, headers, footnotes and endnotes: the pages of the old driver.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  enumerateDocumentSections,
  geometryOfSection,
  layoutHeaderFooterStory,
  layoutSemanticDocument,
} from '../../index.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import type { NotesLayoutInput } from '../../note-layout-input.ts';
import { spaceBeside } from '../../boxes/neighbour-spacing.ts';
import { buildPageRefHits, provisionalNoteMarks } from '../../note-marks.ts';
import { paragraphSectionIndexOf } from '../../note-paragraph-section-index.ts';
import { collectBodyNoteReferences } from '../../note-reference-visibility.ts';
import type { PageFurniture } from '../../semantic-layout.ts';
import type { NoteAreaRecord } from '../../semantic-records.ts';
import { EndNotes, endNoteRuns, endNoteSection, isEndNoteRun } from '../end-notes.ts';
import { flowBlocks } from '../fill/__tests__/box-source.ts';
import { Footnotes } from '../footnotes.ts';
import { NoteStories, type NotesPage } from '../note-stories.ts';
import { PageEnvironments, type PageSection } from '../page-environment.ts';
import type { FlowBlock, FlowFacts } from '../page-filler.ts';
import { emptySection } from '../plain-block.ts';
import { storyPages } from './story-pages.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const width = 280;
const rules = { compatibilityMode: 15, spacesAddUp: false, markFollowsPageBreak: false };

function load(xml: string, name: string): OoxmlPart {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

function furnitureStory(kind: 'hdr' | 'ftr', name: string, lines: number) {
  const content = Array.from({ length: lines }, (_, at) => `<w:p>${run(`${name} ${at}`)}</w:p>`);
  const part = load(
    `<w:${kind} xmlns:w="${W}">${content.join('')}</w:${kind}>`,
    `/word/${name}.xml`
  );
  return layoutHeaderFooterStory(part, width, measurer, 'test');
}

/** `atEnd`: footnotes stand at the end of sections or of the document, as the only notes. */
function document(seed: number, { atEnd = false, emptyEnd = false } = {}) {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const evenAndOddHeaders = share(50);
  const furniture: PageFurniture[] = [];
  const notes = { footnote: [] as string[], endnote: [] as string[] };
  const paragraphs: string[] = [];
  const sectionOf: number[] = [];
  const marks = new Map<number, string>();
  const reference = (kind: 'footnote' | 'endnote'): string => {
    const own = notes[kind];
    const text = run('words of a note '.repeat(1 + random(share(15) ? 30 : 6)));
    own.push(`<w:${kind} w:id="${own.length + 1}"><w:p>${text}</w:p></w:${kind}>`);
    return `<w:r><w:${kind}Reference w:id="${own.length}"/></w:r>`;
  };
  const sections = 1 + random(4);
  for (let section = 0; section < sections; section += 1) {
    const type = ['', 'nextPage', 'oddPage', 'evenPage'][random(4)]!;
    const titlePage = share(40);
    const stories = (kind: 'hdr' | 'ftr') =>
      new Map(
        (['default', 'first', 'even'] as const)
          .filter(() => share(70))
          .map((name) => [name, furnitureStory(kind, `${kind}${section}${name}`, 1 + random(4))])
      );
    furniture.push({
      titlePage,
      evenAndOddHeaders,
      headers: stories('hdr'),
      footers: stories('ftr'),
    });
    const count = 1 + random(14);
    for (let at = 0; at < count; at += 1) {
      const spacing = `<w:spacing w:before="${random(3) * 60}" w:after="${random(3) * 80}"/>`;
      const kind = share(15) && !atEnd ? 'endnote' : 'footnote';
      const text = run('words of text '.repeat(1 + random(12)));
      paragraphs.push(`<w:pPr>${spacing}#</w:pPr>${text}${share(25) ? reference(kind) : ''}`);
      sectionOf.push(section);
    }
    marks.set(
      section === sections - 1 ? -1 : paragraphs.length - 1,
      `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="6000" w:h="${5000 + random(3) * 200}"/><w:pgMar w:top="300" w:right="200" w:bottom="300" w:left="200" w:header="100" w:footer="100"/>${share(30) ? `<w:pgNumType w:start="${random(9)}"/>` : ''}${titlePage ? '<w:titlePg/>' : ''}</w:sectPr>`
    );
  }
  if (emptyEnd) {
    // The last paragraph ends its section, so the section after it holds nothing.
    marks.set(paragraphs.length - 1, marks.get(-1)!);
    furniture.push(furniture[0]!);
  }
  const body = (withSections: boolean): OoxmlPart =>
    load(
      `<w:document xmlns:w="${W}"><w:body>${paragraphs.map((text, at) => `<w:p>${text.replace('#', () => (withSections ? (marks.get(at) ?? '') : ''))}</w:p>`).join('')}${marks.get(-1)}</w:body></w:document>`,
      '/word/document.xml'
    );
  const notesPart = (kind: 'footnote' | 'endnote') =>
    notes[kind].length === 0
      ? null
      : load(
          `<w:${kind}s xmlns:w="${W}">${notes[kind].join('')}</w:${kind}s>`,
          `/word/${kind}s.xml`
        );
  const placement = share(50) ? ('sectEnd' as const) : ('docEnd' as const);
  const footnotes = resolveFootnoteProperties(atEnd ? { pos: placement } : undefined);
  const endnotes = resolveEndnoteProperties(undefined, { pos: placement });
  const input: NotesLayoutInput = {
    footnotesPart: notesPart('footnote'),
    endnotesPart: notesPart('endnote'),
    documentFootnoteProps: footnotes,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: furniture.map(() => footnotes),
    endnotePropsBySection: furniture.map(() => endnotes),
    measurer,
    compatibilityMode: 15,
    producer: 'notes',
  };
  return { body, furniture, evenAndOddHeaders, sectionOf, input };
}

const round = (value: number): number => Math.round(value * 1000) / 1000;
const shownNotes = (area: NoteAreaRecord | null | undefined, sheetTop = 0) =>
  area
    ? area.notes.map((note) => [
        note.scopeId,
        note.mark,
        round(note.box.y - sheetTop),
        round(note.box.height),
      ])
    : [];

function oldPages({ body, furniture, evenAndOddHeaders, input }: ReturnType<typeof document>) {
  const { pages } = layoutSemanticDocument(body(true), 1, {
    measurer,
    compatibilityMode: 15,
    sectionFurniture: furniture,
    evenAndOddHeaders,
    pageMarginSettings: { evenAndOddHeaders, mirrorMargins: false },
    notes: input,
    comparedDriver: true,
  });
  return pages.map(
    ({ box, contentBox, header, footer, fragments, footnotes, endnotes, parityBlank }) => ({
      blank: parityBlank === true,
      room: parityBlank ? [] : [round(contentBox.y - box.y), round(contentBox.height)],
      header: header?.part?.name,
      footer: footer?.part?.name,
      body: fragments.map((part) => [
        part.kind === 'paragraph' ? part.paragraphId : part.id,
        part.kind === 'paragraph' ? part.range.start : 0,
        round(part.box.y),
      ]),
      footnotes: shownNotes(footnotes, box.y),
      endnotes: shownNotes(endnotes, box.y),
    })
  );
}

function newPages(built: ReturnType<typeof document>) {
  const { body, furniture, evenAndOddHeaders, sectionOf, input } = built;
  const part = body(true);
  const session = createLayoutSession();
  const listed = enumerateDocumentSections(part);
  const indexes = paragraphSectionIndexOf(part, listed, 'all-markup', undefined);
  const hits = buildPageRefHits(collectBodyNoteReferences(part, 'all-markup'), indexes);
  const marks = provisionalNoteMarks(hits, input);
  // The text of all sections in one: they have one width, so the boxes are the same.
  layoutSemanticDocument(body(false), 1, {
    measurer,
    session,
    compatibilityMode: 15,
    noteMarks: marks,
    comparedDriver: true,
  });
  const stories = new NoteStories(input, marks);
  const listedRuns = endNoteRuns(hits, input, new Map(furniture.map((_, at) => [at, `s${at}`])));
  const runs = new Map(listedRuns.map((own) => [own.id, own]));
  const [footnotes, endNotes] = [new Footnotes(stories, listedRuns), new EndNotes(stories)];
  const pageOf = (section: number, height: number): NotesPage => ({
    height,
    width,
    section,
    oneColumn: true,
  });
  const text = flowBlocks(session, rules);
  const blocks: FlowBlock[] = [];
  const last = furniture.length - 1;
  const addRuns = (section: number): void => {
    for (const own of listedRuns)
      if (own.after === `s${section}`)
        blocks.push(...endNotes.blocksOf(own, pageOf(section, 1000)));
  };
  for (const [at, block] of text.entries()) {
    const section = sectionOf[at]!;
    const [opensSection, closesSection] = [
      sectionOf[at - 1] !== section,
      sectionOf[at + 1] !== section,
    ];
    // The one paragraph text does not know that a section ends with it.
    const { profile } = block.box;
    const rules = {
      ...profile.rules,
      closesSection: closesSection && section !== last ? ('content' as const) : null,
    };
    blocks.push({
      ...block,
      box: { ...block.box, profile: { ...profile, rules } as typeof profile },
      space: spaceBeside(
        opensSection ? undefined : text[at - 1]!.box.profile.rules,
        rules,
        closesSection ? undefined : text[at + 1]!.box.profile.rules,
        { spacesAddUp: false, opensDocument: at === 0 }
      ),
      section: `s${section}`,
      opensSection,
      closesSection,
    });
    if (closesSection) addRuns(section);
  }
  if (sectionOf.at(-1) !== last) {
    blocks.push(emptySection(`s${last}`, width));
    addRuns(last);
  }
  const settings = { evenAndOddHeaders, mirrorMargins: false };
  const sections = new Map(
    listed.map(({ properties }, at): [string, PageSection] => [
      `s${at}`,
      {
        id: `s${at}`,
        properties,
        geometry: geometryOfSection(properties, settings),
        furniture: furniture[at]!,
        notesRestart: 'continuous',
      },
    ])
  );
  const top = runs.size > 0 ? endNotes.topOf(pageOf(0, 1000)) : 0;
  const environments = new PageEnvironments(
    sections,
    new Map([...runs].map(([id, { after }]) => [id, { after, top }])),
    evenAndOddHeaders
  );
  const numberOf = (section: string): number => Number(/s(\d+)$/.exec(section)![1]);
  const facts = {
    section: (section: string) =>
      isEndNoteRun(section)
        ? endNoteSection(width, 10)
        : {
            columns: [{ x: 0, width }],
            separator: false,
            left: 10,
            sharesSheet: false,
            balances: false,
            ...(sections.get(section)!.properties.pageNumbering?.start === undefined
              ? {}
              : { restart: sections.get(section)!.properties.pageNumbering!.start! }),
          },
    footnotes: ({ section }, height) => footnotes.on(pageOf(numberOf(section), height)),
  } as Partial<FlowFacts> as FlowFacts;
  const pages = storyPages(blocks, facts, rules, (...place) => environments.of(...place));
  const blockAt = (id: string): FlowBlock => blocks.find((block) => block.id === id)!;
  return pages.map(({ fill: { content, end }, section, counts, opens }, index) => {
    const blank = end.blankBefore === true;
    const sheet = environments.sheet(section, counts, opens, {
      pageNumber: counts.number,
      pageCount: pages.length,
      sectionPageCount: pages.length,
      sheetNumber: index + 1,
    });
    const { contentBox } = sheet;
    const page = pageOf(numberOf(section), contentBox.height);
    const shift = isEndNoteRun(section) && !opens ? top : 0;
    const area = content.notes && footnotes.record(content.notes, page, contentBox);
    const endArea = endNotes.record(content.placed, blockAt, runs, page, contentBox, shift);
    return {
      blank,
      room: blank ? [] : [round(contentBox.y), round(contentBox.height)],
      header: blank ? undefined : sheet.header?.part?.name,
      footer: blank ? undefined : sheet.footer?.part?.name,
      body: content.placed
        .filter(({ block }) => !isEndNoteRun(blockAt(block).section))
        .map((own) => [own.block, own.from.offset, round(own.y)]),
      footnotes: shownNotes(area),
      endnotes: shownNotes(endArea),
    };
  });
}

/**
 * Documents whose pages differ on purpose.
 * - 'opens': the old driver left a line on a page without any part of its footnote.
 * - 'after notes': the first paragraph of a section stands below the endnotes of the one before,
 *   and not below its text, so only the space after the notes joins with its space before.
 * - 'number': a sheet of endnotes makes the next page an even one, and the old driver kept the
 *   header and the room that it had as an odd one.
 * - 'own sheet': the rest of a section's endnotes stood on the sheet of the empty section after it.
 */
type Reason = 'opens' | 'after notes' | 'number' | 'own sheet';

const every = (seeds: readonly number[], reason: Reason): Record<number, Reason> =>
  Object.fromEntries(seeds.map((seed) => [seed, reason]));

const OPENS = every([4, 5, 14, 34, 36, 37, 45, 46], 'opens');
const AFTER_NOTES = every([6, 8, 29, 44, 50, 58], 'after notes');

const KINDS: readonly (readonly [
  string,
  Parameters<typeof document>[1],
  Readonly<Record<number, Reason>>,
])[] = [
  ['random documents', {}, { ...OPENS, ...AFTER_NOTES }],
  [
    'documents with footnotes at the end of sections or of the document',
    { atEnd: true },
    { ...AFTER_NOTES, ...every([2, 7, 9, 13, 27, 31, 35, 41, 54], 'after notes'), 55: 'number' },
  ],
  [
    'documents that end with an empty section',
    { emptyEnd: true },
    { ...OPENS, ...AFTER_NOTES, 21: 'own sheet' },
  ],
];

for (const [name, how, differs] of KINDS)
  test(`${name} have the pages of the old driver`, () => {
    for (let seed = 1; seed <= 60; seed += 1) {
      const built = document(seed, how);
      const [pages, old] = [newPages(built), oldPages(built)];
      if (seed in differs) expect({ seed, pages }).not.toEqual({ seed, pages: old });
      else expect({ seed, pages }).toEqual({ seed, pages: old });
    }
  }, 120_000);
