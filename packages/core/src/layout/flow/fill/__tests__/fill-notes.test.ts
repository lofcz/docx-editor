// Footnotes in the page filler against the reserve search of the old driver, page by page.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../index.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../../store/package/note-properties.ts';
import {
  buildPageRefHits,
  provisionalNoteMarks,
  type NotesLayoutInput,
} from '../../../note-pagination.ts';
import { collectBodyNoteReferences } from '../../../note-reference-visibility.ts';
import type { SemanticLayout, TableFragmentRecord } from '../../../semantic-records.ts';
import { randomFrom } from '../../__tests__/toy-story.ts';
import { endsFlow, type FlowToken } from '../../flow-token.ts';
import { Footnotes } from '../../footnotes.ts';
import { NoteStories, type NotesPage } from '../../note-stories.ts';
import type { FlowFacts, PlacedBox, PlacedNotes } from '../../page-filler.ts';
import { BlockReader } from '../block-reader.ts';
import { columnFiller } from '../fill-column.ts';
import { fillBesideNotes } from '../note-room.ts';
import { noteReferencesOfRow } from '../table-notes.ts';
import { tableRules } from '../table-rows.ts';
import { cursorAt, flowBlocks } from './box-source.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 260,
  height: 300,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const [width, height] = [240, 280];
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

export interface NoteStory {
  readonly body: string;
  readonly notes: string;
}

const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const words = (count: number) => 'words of text '.repeat(count);

export function story(seed: number, tables = 0): NoteStory {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const properties = (extra = ''): string =>
    `<w:pPr>${share(12) ? '<w:keepNext/>' : ''}${share(8) ? '<w:keepLines/>' : ''}${share(15) ? '<w:widowControl w:val="0"/>' : ''}<w:spacing w:before="${random(3) * 60}" w:after="${random(3) * 80}" w:line="${240 + random(2) * 60}" w:lineRule="auto"/>${extra}</w:pPr>`;
  const notes: string[] = [];
  const reference = (): string => {
    const paragraphs = share(20) ? 2 : 1;
    const long = share(12);
    notes.push(
      Array.from(
        { length: paragraphs },
        () =>
          `<w:p><w:pPr><w:spacing w:before="0" w:after="${random(2) * 40}"/></w:pPr>${run(words(1 + random(long ? 70 : 9)))}</w:p>`
      ).join('')
    );
    return `<w:r><w:footnoteReference w:id="${notes.length}"/></w:r>`;
  };
  const table = (): string => {
    const columns = 1 + random(3);
    const cell = (): string =>
      `<w:tc><w:tcPr><w:tcW w:w="${Math.floor(4600 / columns)}" w:type="dxa"/></w:tcPr>${Array.from(
        { length: 1 + random(2) },
        () =>
          `<w:p>${properties()}${run(words(1 + random(share(20) ? 16 : 5)))}${share(4) ? reference() : ''}</w:p>`
      ).join('')}</w:tc>`;
    const row = (at: number): string =>
      `<w:tr><w:trPr>${at === 0 ? '<w:tblHeader/>' : ''}${share(12) ? '<w:cantSplit/>' : ''}</w:trPr>${Array.from({ length: columns }, cell).join('')}</w:tr>`;
    return `<w:tbl><w:tblPr><w:tblW w:w="4600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>${`<w:gridCol w:w="${Math.floor(4600 / columns)}"/>`.repeat(columns)}</w:tblGrid>${Array.from({ length: 2 + random(8) }, (_, at) => row(at)).join('')}</w:tbl>`;
  };
  const body = Array.from({ length: 6 + random(24) }, () => {
    if (tables && share(tables)) return table();
    const count = 1 + random(3);
    const runs = Array.from(
      { length: count },
      () => run(words(1 + random(7))) + (share(18) ? reference() : '')
    );
    return `<w:p>${properties()}${runs.join('')}</w:p>`;
  }).join('');
  return {
    body,
    notes: notes.map((text, at) => `<w:footnote w:id="${at + 1}">${text}</w:footnote>`).join(''),
  };
}

type Placed = readonly [string, number, number, number];
interface Shown {
  readonly body: readonly Placed[];
  readonly notes: readonly Placed[];
}
const round = (value: number): number => Math.round(value * 1000) / 1000;

/** The rows of a table on a page: which, how they go on, and how high they are. */
const shownRows = ({ tableId, rows, box }: TableFragmentRecord): Placed => [
  `${tableId} ${rows
    .map(
      (row) =>
        `${row.isHeaderRepeat ? 'repeat ' : ''}${row.isContinuation ? '>' : ''}${row.rowIndex}${row.hasContinuation ? '>' : ''}:${round(row.box.height)}`
    )
    .join(' ')}`,
  rows.length,
  0,
  round(box.y),
];

const oldPages = (layout: SemanticLayout): Shown[] =>
  layout.pages.map(({ fragments, footnotes, box, contentBox }) => ({
    body: fragments.map((part) => {
      if (part.kind !== 'paragraph') return shownRows(part);
      return [part.paragraphId, part.range.start, part.range.end, round(part.box.y)];
    }),
    notes: (footnotes?.notes ?? []).map((note) => [
      note.scopeId,
      note.fragments.length,
      note.fragments.reduce(
        (lines, part) => lines + (part.kind === 'paragraph' ? part.lines.length : 1),
        0
      ),
      round(note.box.y - contentBox.y + 0 * box.y),
    ]),
  }));

export function bothWays({ body, notes }: NoteStory, compatibilityMode: number) {
  const document = load(
    `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
    '/word/document.xml'
  );
  const footnotesPart = load(
    `<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>${notes}</w:footnotes>`,
    '/word/footnotes.xml'
  );
  const [footnotes, endnotes] = [resolveFootnoteProperties(), resolveEndnoteProperties()];
  const input: NotesLayoutInput = {
    footnotesPart,
    endnotesPart: null,
    documentFootnoteProps: footnotes,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: [footnotes],
    endnotePropsBySection: [endnotes],
    measurer,
    compatibilityMode,
    producer: 'notes',
  };
  const session = createLayoutSession();
  const options = {
    measurer,
    geometry,
    session,
    compatibilityMode,
    notes: input,
    comparedDriver: true,
  };
  const layout = layoutSemanticDocument(document, 1, options);
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks = flowBlocks(session, rules);
  const hits = buildPageRefHits(collectBodyNoteReferences(document, 'all-markup'), new Map());
  const source = new Footnotes(new NoteStories(input, provisionalNoteMarks(hits, input)));
  const page: NotesPage = { height, width, section: 0, oneColumn: true };
  const facts = {
    section: () => ({
      columns: [{ x: 0, width }],
      separator: false,
      left: geometry.margin.left,
      sharesSheet: false,
      balances: false,
    }),
  } as Partial<FlowFacts> as FlowFacts;
  const fill = columnFiller(rules, tableRules(rules));
  const at = new Map(blocks.map(({ id }, place) => [id, place]));
  const end = (id: string): number => {
    const { profile } = blocks[at.get(id)!]!.box;
    return profile.kind === 'paragraph' ? profile.lines.offsets.at(-1)! : 0;
  };
  const filled: Shown[] = [];
  const contents: { readonly placed: readonly PlacedBox[]; readonly notes: PlacedNotes | null }[] =
    [];
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: 0 },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    const from = start;
    const { text, placed, rest } = fillBesideNotes(source.on(page), from.notes, (room) =>
      fill(
        from,
        new BlockReader(cursorAt(blocks, from.at ? at.get(from.at.block)! : blocks.length, facts)),
        {
          section: 'section',
          column: 0,
          x: 0,
          width,
          top: 0,
          bottom: height,
          opensPage: true,
          arrivesMoved: false,
        },
        { notes: room, floats: null }
      )
    );
    contents.push({ placed: text.placed, notes: placed });
    filled.push({
      body: text.placed.map((part) => {
        const { profile } = blocks[at.get(part.block)!]!.box;
        if (profile.kind === 'table') {
          return shownRows(part.rows!);
        }
        return [part.block, part.from.offset, part.to?.offset ?? end(part.block), round(part.y)];
      }),
      notes: (placed?.pieces ?? []).map((piece) => {
        const { notes: records } = source.record(placed!, page, { x: 10, y: 10, width, height });
        const { fragments } = records[placed!.pieces.indexOf(piece)]!;
        return [
          piece.scope,
          fragments.length,
          fragments.reduce(
            (lines, part) => lines + (part.kind === 'paragraph' ? part.lines.length : 1),
            0
          ),
          round(piece.y),
        ];
      }),
    });
    if (filled.length > 200) throw new Error('The filler makes no progress');
    start = { ...text.end, notes: rest };
  }
  return { old: oldPages(layout), filled, contents, blocks, layout };
}

/**
 * Stories whose pages differ on purpose, by the rule that the new filler keeps.
 * - 'opens': a line stands on a page only with the first part of its note. The old driver left
 *   the line and put the whole note on the next page.
 * - 'fills': the old search ended with room that the text and its notes could use.
 * - 'chain': a chain of kept paragraphs above notes moves as it does on a page without notes.
 */
const DIFFERS: Readonly<Record<string, 'opens' | 'fills' | 'chain'>> = {
  '5/12': 'chain',
  '11/12': 'opens',
  '11/15': 'opens',
  '13/12': 'fills',
  '16/12': 'fills',
  '21/12': 'fills',
  '22/12': 'opens',
  '23/12': 'fills',
  '38/12': 'fills',
  '38/15': 'fills',
  '52/12': 'fills',
  '52/15': 'fills',
  '59/12': 'opens',
  '59/15': 'opens',
  '60/12': 'opens',
  '62/12': 'fills',
  '79/12': 'fills',
  '79/15': 'fills',
  '87/12': 'chain',
  '99/12': 'opens',
  '100/12': 'fills',
  '100/15': 'fills',
};

test('random stories with footnotes have the pages of the old driver', () => {
  for (let seed = 1; seed <= 100; seed += 1)
    for (const mode of [15, 12]) {
      const { old, filled } = bothWays(story(seed), mode);
      const name = `${seed}/${mode}`;
      if (name in DIFFERS) expect({ name, pages: filled }).not.toEqual({ name, pages: old });
      else expect({ name, pages: filled }).toEqual({ name, pages: old });
    }
}, 120_000);

test('the first part of a note is on the page of its line, and no note is lost', () => {
  for (let seed = 101; seed <= 200; seed += 1) {
    const { contents, blocks } = bothWays(story(seed), seed % 2 ? 15 : 12);
    const opened: string[] = [];
    for (const { placed, notes } of contents) {
      const cited = placed.flatMap(({ block, from, to }) => {
        const { profile } = blocks.find(({ id }) => id === block)!.box;
        if (profile.kind !== 'paragraph') return [];
        return (
          profile.notes
            // The second line of a paragraph stays with the first, also when its note has no room.
            .filter(({ line }) => line !== 1)
            .filter(({ offset }) => offset >= from.offset && offset < (to?.offset ?? Infinity))
            .map(({ note }) => note)
        );
      });
      const here = (notes?.pieces ?? []).filter((piece) => !piece.opened).map(({ scope }) => scope);
      // Only a note that waits for the rest of another one opens later than its line.
      const waits = notes?.pieces.some(({ to }) => to) ?? false;
      if (!waits) expect(here).toEqual(expect.arrayContaining(cited));
      opened.push(...here);
    }
    expect(opened).toEqual(
      blocks.flatMap(({ box: { profile } }) => profile.notes?.map(({ note }) => note) ?? [])
    );
  }
}, 120_000);

/** The notes that the rows of a page refer to, in order. */
const citedByRows = ({ rows }: TableFragmentRecord, compatibilityMode: number): string[] =>
  rows.flatMap((row) =>
    noteReferencesOfRow(row, {
      blockTop: 0,
      movable: false,
      pageHeight: height,
      compatibilityMode,
    }).flatMap(({ references }) => references.map(({ note }) => note))
  );

test('no note of a table row is lost, and more of them stand on the page of their row', () => {
  const apart = { filled: 0, old: 0 };
  for (let seed = 1; seed <= 16; seed += 1)
    for (const mode of [15, 12]) {
      const { contents, blocks, layout } = bothWays(story(seed, 35), mode);
      const [cited, opened]: string[][] = [[], []];
      for (const { placed, notes } of contents) {
        const here = notes?.pieces ?? [];
        opened!.push(...here.filter(({ opened }) => !opened).map(({ scope }) => scope));
        for (const { block, from, to, rows } of placed) {
          const { profile } = blocks.find(({ id }) => id === block)!.box;
          const names =
            profile.kind === 'table'
              ? citedByRows(rows!, mode)
              : profile.notes
                  .filter(({ offset }) => offset >= from.offset)
                  .filter(({ offset }) => offset < (to?.offset ?? Infinity))
                  .map(({ note }) => note);
          cited!.push(...names);
          if (rows)
            apart.filled += names.filter(
              (name) => !here.some(({ scope }) => scope === name)
            ).length;
        }
      }
      expect({ seed, mode, notes: opened!.sort() }).toEqual({ seed, mode, notes: cited!.sort() });
      for (const { fragments, footnotes } of layout.pages)
        for (const part of fragments)
          if (part.kind === 'table')
            apart.old += citedByRows(part, mode).filter(
              (name) => !footnotes?.notes.some(({ scopeId }) => scopeId === name)
            ).length;
    }
  // What is left are rows that cannot move on: header rows, and rows that open their page.
  expect(apart.filled).toBeLessThan(apart.old);
}, 120_000);
