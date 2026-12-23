// Any table on any page: headers that repeat, merges, tables in cells, heights, keeps, page breaks
// and footnotes in the cells, in one column and in two. Every layout ends, shows all the text of
// the document once, and is after any edit the one that a fresh layout gives.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument, type SemanticLayout } from '../../index.ts';
import type { BlockFragmentRecord } from '../../semantic-records.ts';
import { story, type Mix } from '../fill/__tests__/table-stories.ts';
import { documentWithNotes } from '../fill/floats/__tests__/positioned-stories.ts';
import { shown } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(240_000);

const SEEDS = 12;

type Random = ReturnType<typeof randomFrom>;

const MIXES: Readonly<Record<string, Mix>> = {
  merges: { merges: true, heights: true },
  'merges and keeps': { merges: true, keeps: true, breaks: true, spacing: true },
  'tables in cells': { nested: true, keeps: true, heights: true, breaks: true },
};

/** The body with a footnote behind some of its paragraphs, in cells too. */
function withReferences(body: string, random: Random): string {
  let cited = 0;
  return body.replace(/<\/w:t><\/w:r><\/w:p>/g, (end) =>
    random(8) === 0
      ? `</w:t></w:r><w:r><w:footnoteReference w:id="${(cited += 1)}"/></w:r></w:p>`
      : end
  );
}

/** The mark of a section in two columns. */
const TWO_COLUMNS =
  '<w:p><w:pPr><w:sectPr><w:pgSz w:w="6400" w:h="4400"/><w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="200" w:header="0" w:footer="0" w:gutter="0"/><w:cols w:num="2" w:space="200"/></w:sectPr></w:pPr></w:p><w:p/>';

const elementsIn = ({
  children,
}: {
  readonly children: readonly OoxmlNode[];
}): readonly OoxmlElement[] =>
  children.filter((child): child is OoxmlElement => child.kind !== 'textValue');
const textIn = (node: OoxmlNode): string =>
  node.kind === 'textValue' ? node.value : node.children.map(textIn).join('');
const letters = (text: string): string => text.replace(/\s/g, '');

/** `w:vMerge` without a value (CT_VMerge, ECMA-376 Part 1, 17.4.84). */
const continuesMerge = (cell: OoxmlElement): boolean =>
  elementsIn(cell)
    .filter(({ localName }) => localName === 'tcPr')
    .flatMap(elementsIn)
    .some(({ localName, attributes }) => localName === 'vMerge' && attributes.length === 0);

const cellsOf = (row: OoxmlElement): readonly OoxmlElement[] =>
  elementsIn(row).filter(({ localName }) => localName === 'tc');
const isExact = (row: OoxmlElement | undefined): boolean =>
  JSON.stringify(row?.children[0])?.includes('"exact"') === true;

/** The cell stands in a row of exact height, or its merge does in part. */
function isCutIn(rows: readonly OoxmlElement[], at: number, column: number): boolean {
  let last = at;
  while (rows[last + 1] && continuesMerge(cellsOf(rows[last + 1]!)[column]!)) last += 1;
  return rows.slice(at, last + 1).some(isExact);
}

/**
 * The text of each paragraph, and of those that a page need not show in full: a row of exact
 * height (`w:hRule="exact"`, ECMA-376 Part 1, 17.4.80) cuts what is higher.
 */
function textsOf(part: OoxmlPart): Map<string, { text: string; isCut: boolean }> {
  const texts = new Map<string, { text: string; isCut: boolean }>();
  const visit = (element: OoxmlElement, isCut: boolean): void => {
    // A cell that a merge goes on through shows the text of the cell that starts it.
    if (element.localName === 'tc' && continuesMerge(element)) return;
    if (element.kind === 'paragraph') {
      const runs = elementsIn(element).filter(({ localName }) => localName === 'r');
      texts.set(element.id, { text: letters(runs.map(textIn).join('')), isCut });
      return;
    }
    if (element.localName === 'tbl') {
      const rows = elementsIn(element).filter(({ localName }) => localName === 'tr');
      for (const [at, row] of rows.entries())
        for (const [column, cell] of cellsOf(row).entries())
          visit(cell, isCut || isCutIn(rows, at, column));
      return;
    }
    for (const child of elementsIn(element)) visit(child, isCut);
  };
  visit(part.root, false);
  return texts;
}

/** The same as the pages show it. A header row counts where it stands first. */
function shownTexts({ pages }: SemanticLayout): Map<string, string> {
  const texts = new Map<string, string>();
  const visit = (block: BlockFragmentRecord): void => {
    if (block.kind === 'table') {
      for (const { isHeaderRepeat, cells } of block.rows)
        if (!isHeaderRepeat) for (const { blocks } of cells) blocks.forEach(visit);
      return;
    }
    const spans = block.lines.flatMap((line) => line.spans.filter(({ noteNav }) => !noteNav));
    const text = letters(spans.map((span) => span.text).join(''));
    texts.set(block.paragraphId, (texts.get(block.paragraphId) ?? '') + text);
  };
  for (const { fragments } of pages) fragments.forEach(visit);
  return texts;
}

/** The pages with 0 for -0. */
const plain = (layout: SemanticLayout): unknown => JSON.parse(JSON.stringify(shown(layout)));

/** The paragraphs whose text the pages lack or show twice. */
function wrongTexts(part: OoxmlPart, layout: SemanticLayout): readonly string[] {
  const texts = shownTexts(layout);
  return [...textsOf(part)].flatMap(([id, { text, isCut }]) => {
    const seen = texts.get(id) ?? '';
    const isRight = isCut ? text.startsWith(seen) : seen === text;
    return isRight ? [] : [`${id}: ${seen.length} of ${text.length} letters`];
  });
}

/** Pushes every table down by a line, over the ends of pages. */
function pushed(part: OoxmlPart): OoxmlPart {
  const paragraphId = [...textsOf(part).keys()][0]!;
  const result = applyTreeOp(part, { op: 'splitParagraph', paragraphId, offset: 0 });
  return result.ok ? result.part : part;
}

const spacing = { localName: 'spacing', attributes: { before: '80', after: '0' } };
/** What a paragraph can say about its page, with or without the space that it leaves. */
const PROPERTIES = [
  [],
  [spacing],
  [{ localName: 'keepNext' }, spacing],
  [{ localName: 'keepNext' }],
  [{ localName: 'pageBreakBefore' }],
];

function edited(part: OoxmlPart, random: Random): OoxmlPart {
  const ids = [...textsOf(part).keys()];
  const at = random(ids.length);
  const paragraphId = ids[at]!;
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    { op: 'splitParagraph', paragraphId, offset: 0 },
    { op: 'insertText', paragraphId, offset: 0, text: random(2) ? 'x' : 'many words '.repeat(9) },
    { op: 'joinParagraphs', firstId: paragraphId, secondId: ids[at + 1] ?? paragraphId },
    { op: 'setParagraphProperties', paragraphId, properties: PROPERTIES[random(5)]! },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

test('a row that ends a merge breaks where only the rule above it does not fit the page', () => {
  const text = (before: number, after: number, words: number): string =>
    `<w:p><w:pPr><w:spacing w:before="${before}" w:after="${after}"/></w:pPr><w:r><w:t xml:space="preserve">${'words of text '.repeat(words)}</w:t></w:r></w:p>`;
  const cell = (content: string, merge = ''): string =>
    `<w:tc><w:tcPr><w:tcW w:w="2300" w:type="dxa"/>${merge}</w:tcPr>${content}</w:tc>`;
  const row = (content: string): string =>
    `<w:tr>${cell(content)}${cell('<w:p/>', '<w:vMerge/>')}</w:tr>`;
  for (let before = 90; before <= 150; before += 1) {
    const table =
      '<w:tbl><w:tblPr><w:tblW w:type="dxa" w:w="4600"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:insideV w:val="single" w:sz="4"/></w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2300"/><w:gridCol w:w="2300"/></w:tblGrid>' +
      `<w:tr>${cell(text(0, 160, 3) + text(60, 160, 2))}${cell(text(60, 80, 0) + text(60, 0, 3), '<w:vMerge w:val="restart"/>')}</w:tr>` +
      `${row(text(60, 80, 0) + text(before, 0, 18))}${row(text(0, 80, 0))}${row(text(60, 80, 3))}</w:tbl><w:p/>`;
    const { part, options } = documentWithNotes('<w:p/>'.repeat(8) + table, 1, 12);
    const layout = layoutSemanticDocument(part, 1, options);
    expect({ before, wrong: wrongTexts(part, layout) }).toEqual({ before, wrong: [] });
  }
});

for (const [name, mix] of Object.entries(MIXES))
  test(`any table shows all its text, also after edits: ${name}`, () => {
    let edits = 0;
    for (let seed = 1; seed <= SEEDS; seed += 1) {
      const random = randomFrom(seed + 900);
      // The paragraph in front takes the edits that push the rest down.
      const text = '<w:p/>' + withReferences(story(seed, mix), random);
      const body = text + (seed % 3 === 0 ? TWO_COLUMNS : '');
      const { part, options } = documentWithNotes(body, seed, seed % 4 === 0 ? 12 : 15);
      const session = createLayoutSession();
      let version = part;
      for (let step = 0; step < 16; step += 1) {
        const next = step === 0 ? version : step % 4 ? pushed(version) : edited(version, random);
        if (next === version && step > 0) continue;
        version = next;
        edits += 1;
        const story = `${name}, ${seed}, step ${step}`;
        const layout = layoutSemanticDocument(version, step + 1, { ...options, session });
        expect({ story, wrong: wrongTexts(version, layout) }).toEqual({ story, wrong: [] });
        const fresh = layoutSemanticDocument(version, step + 1, options);
        expect({ story, pages: plain(layout) }).toEqual({ story, pages: plain(fresh) });
      }
    }
    expect(edits).toBeGreaterThan(SEEDS * 5);
  });
