// Endnotes as blocks of the flow against the pages that the old driver adds after the text.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import {
  buildPageRefHits,
  provisionalNoteMarks,
  type NotesLayoutInput,
} from '../../note-pagination.ts';
import { collectBodyNoteReferences } from '../../note-reference-visibility.ts';
import type { NoteAreaRecord } from '../../semantic-records.ts';
import { EndNotes, endNoteRunId, endNoteSection, type EndNoteRun } from '../end-notes.ts';
import { pageFiller } from '../fill/fill-page.ts';
import { cursorAt, flowBlocks } from '../fill/__tests__/box-source.ts';
import { endsFlow, type FlowToken } from '../flow-token.ts';
import { NoteStories } from '../note-stories.ts';
import type { FlowFacts, PageEnvironment, SectionFlow } from '../page-filler.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = { width: 260, height: 300, margin: { top: 10, right: 10, bottom: 10, left: 10 } };
const [width, height] = [240, 280];
const contentBox = { x: 10, y: 10, width, height };
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;

function story(seed: number) {
  const random = randomFrom(seed);
  const spacing = () =>
    `<w:pPr><w:spacing w:before="${random(3) * 40}" w:after="${random(3) * 60}"/></w:pPr>`;
  const words = (count: number) => run('words of text '.repeat(count));
  let notes = '';
  let count = 0;
  const reference = () => {
    count += 1;
    const paragraphs = Array.from(
      { length: 1 + random(3) },
      () => `<w:p>${spacing()}${words(1 + random(random(5) === 0 ? 90 : 14))}</w:p>`
    );
    notes += `<w:endnote w:id="${count}">${paragraphs.join('')}</w:endnote>`;
    return `<w:r><w:endnoteReference w:id="${count}"/></w:r>`;
  };
  const body = Array.from(
    { length: 1 + random(14) },
    (_, at) =>
      `<w:p>${spacing()}${words(1 + random(12))}${at === 0 || random(3) === 0 ? reference() : ''}</w:p>`
  ).join('');
  return { body, notes };
}

const round = (value: number): number => Math.round(value * 1000) / 1000;
const shown = (area: NoteAreaRecord | null | undefined) =>
  area && {
    rules: [area.separator, ...(area.laterSeparators ?? [])].map(
      (rule) => rule && [rule.kind, round(rule.box.y)]
    ),
    box: [round(area.box.y), round(area.box.height)],
    notes: area.notes.map((note) => [
      note.scopeId,
      note.mark,
      note.continuation ?? false,
      round(note.box.y),
      round(note.box.height),
      note.fragments.map((part) => [
        round(part.box.y),
        part.kind === 'paragraph' ? [part.range.start, part.range.end] : part.id,
      ]),
    ]),
  };

function bothWays(seed: number, compatibilityMode: number) {
  const { body, notes } = story(seed);
  const document = load(
    `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
    '/word/document.xml'
  );
  const endnotesPart = load(
    `<w:endnotes xmlns:w="${W}">${notes}</w:endnotes>`,
    '/word/endnotes.xml'
  );
  const [footnotes, endnotes] = [resolveFootnoteProperties(), resolveEndnoteProperties()];
  const input: NotesLayoutInput = {
    footnotesPart: null,
    endnotesPart,
    documentFootnoteProps: footnotes,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: [footnotes],
    endnotePropsBySection: [endnotes],
    measurer,
    compatibilityMode,
    producer: 'notes',
  };
  const session = createLayoutSession();
  const layout = layoutSemanticDocument(document, 1, {
    measurer,
    geometry,
    session,
    compatibilityMode,
    notes: input,
    comparedDriver: true,
  });
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const hits = buildPageRefHits(collectBodyNoteReferences(document, 'all-markup'), new Map());
  const marks = provisionalNoteMarks(hits, input);
  const endNotes = new EndNotes(new NoteStories(input, marks));
  const id = endNoteRunId('section', 'docEnd');
  const all: EndNoteRun = {
    id,
    after: 'section',
    placement: 'docEnd',
    scopes: hits.map(({ noteId }) => `endnote:${noteId}`),
  };
  const page = { height, width, section: 0, oneColumn: true };
  const blocks = [...flowBlocks(session, rules), ...endNotes.blocksOf(all, page)];
  const text: SectionFlow = {
    columns: [{ x: 0, width }],
    separator: false,
    left: 10,
    sharesSheet: false,
    balances: false,
  };
  const facts = {
    section: (section: string) => (section === id ? endNoteSection(width, 10) : text),
  } as Partial<FlowFacts> as FlowFacts;
  const fill = pageFiller(rules);
  const pages: ReturnType<typeof shown>[] = [];
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: 0 },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    const first = blocks.findIndex((block) => block.id === start.at!.block);
    const { section, opensSection } = blocks[first]!;
    const shift = section === id && !opensSection ? endNotes.topOf(page) : 0;
    const environment: PageEnvironment = {
      key: String(shift),
      section,
      geometry,
      variant: 'default',
      headerBottom: shift,
      footerTop: 0,
      notesRestart: 'continuous',
    };
    const { content, end } = fill(start, cursorAt(blocks, first, facts), environment);
    pages.push(
      shown(
        endNotes.record(
          content.placed,
          (name) => blocks.find((block) => block.id === name)!,
          new Map([[id, all]]),
          page,
          contentBox,
          shift
        )
      ) ?? null
    );
    if (pages.length > 100) throw new Error('The filler makes no progress');
    start = end;
  }
  const old = layout.pages.map(
    ({ endnotes: area, box }) =>
      shown(
        area && {
          ...area,
          box: { ...area.box, y: area.box.y - box.y },
          ...(area.separator
            ? {
                separator: {
                  ...area.separator,
                  box: { ...area.separator.box, y: area.separator.box.y - box.y },
                },
              }
            : {}),
          notes: area.notes.map((note) => ({
            ...note,
            box: { ...note.box, y: note.box.y - box.y },
          })),
        }
      ) ?? null
  );
  return { old, pages };
}

const KEEPS_WIDOWS = new Set([12, 57]);

test('endnotes stand on the pages of the old driver, for random stories', () => {
  for (let seed = 1; seed <= 60; seed += 1)
    for (const mode of [15, 12]) {
      const { old, pages } = bothWays(seed, mode);
      // A paragraph of a note keeps two lines together on every page. The old driver left one
      // line alone at the end of a page that held only notes.
      if (KEEPS_WIDOWS.has(seed)) expect(pages).not.toEqual(old);
      else expect({ seed, mode, pages }).toEqual({ seed, mode, pages: old });
    }
}, 120_000);
