// A new box for changed text gives the layout that a fresh pass gives, and a pass after it too.

import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
  type LayoutSession,
  type SemanticLayout,
} from '../index.ts';
import { editedParagraphTestRecorder } from '../paragraph-edit-reuse.ts';
import { KeptPages, type KeptPagesRefusal } from '../kept-pages.ts';

// Many fresh layouts to compare with.
setDefaultTimeout(120_000);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 300,
  height: 160,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const measurer = createFixedMeasurer(6, 14);

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const cache = createParagraphLayoutCache<never>({ maxEntries: 500 });
const lay = (part: OoxmlPart, revision: number, session?: LayoutSession): SemanticLayout =>
  layoutSemanticDocument(part, revision, {
    measurer,
    geometry,
    ...(session ? { session, cache } : {}),
  });

const run = (text: string, properties = '') =>
  `<w:r>${properties ? `<w:rPr>${properties}</w:rPr>` : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string, properties = '') =>
  `<w:p>${properties ? `<w:pPr>${properties}</w:pPr>` : ''}${content}</w:p>`;
const words = (count: number) => 'some words of text '.repeat(count);

/** One editor: a document, its session, what it shows, and the boxes. */
class Editor {
  part: OoxmlPart;
  shown: SemanticLayout;
  revision = 1;
  readonly pages = new KeptPages();
  session = createLayoutSession();

  constructor(body: string) {
    this.part = load(body);
    this.shown = lay(this.part, 1, this.session);
  }

  paragraphs(): string[] {
    const ids = new Set<string>();
    for (const page of this.shown.pages)
      for (const fragment of page.fragments)
        if (fragment.kind === 'paragraph') ids.add(fragment.paragraphId);
    return [...ids];
  }

  cellParagraphs(): string[] {
    const ids = new Set<string>();
    for (const page of this.shown.pages)
      for (const fragment of page.fragments)
        if (fragment.kind === 'table')
          for (const row of fragment.rows)
            for (const cell of row.cells)
              for (const block of cell.blocks)
                if (block.kind === 'paragraph') ids.add(block.paragraphId);
    return [...ids];
  }

  /** Inserts or deletes text. Whether the box was enough. */
  edit(paragraphId: string, offset: number, text: string | null): boolean {
    const applied = applyTreeOp(
      this.part,
      text === null
        ? { op: 'deleteText', paragraphId, start: offset, end: offset + 1 }
        : { op: 'insertText', paragraphId, offset, text }
    );
    if (!applied.ok) throw new Error(JSON.stringify(applied));
    const before = this.part;
    this.part = applied.part;
    this.revision += 1;
    const made = this.pages.update(this.session, this.shown, {
      paragraphId,
      before,
      after: this.part,
      revision: this.revision,
      reservations: undefined,
      collapse: undefined,
    });
    this.shown = made?.layout ?? lay(this.part, this.revision, this.session);
    return made !== null;
  }

  /** What is shown equals a layout from nothing. */
  check(): void {
    const fresh = lay(this.part, this.revision);
    expect(this.shown.pages).toEqual(fresh.pages);
    expect(this.shown.contentControls).toEqual(fresh.contentControls);
  }

  /** Goes on with a session that knows nothing. */
  restart(): void {
    this.session = createLayoutSession();
    this.pass();
  }

  pass(): void {
    this.shown = lay(this.part, this.revision, this.session);
  }
}

const control = (content: string) =>
  `<w:sdt><w:sdtPr><w:id w:val="7"/><w:alias w:val="Block"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;

/** Every kind of paragraph that a box can take, over several pages. */
const MIXED =
  paragraph(run(words(6))) +
  paragraph(run('Bold ', '<w:b/>') + run('and larger', '<w:sz w:val="40"/>') + run(words(2))) +
  paragraph(run('Right'), '<w:jc w:val="right"/>') +
  paragraph(run(words(4)), '<w:jc w:val="both"/><w:ind w:left="400" w:hanging="200"/>') +
  control(paragraph(run('In a block. ' + words(3))) + paragraph(run('Short.'))) +
  paragraph(run('Tab') + '<w:r><w:tab/></w:r>' + run('then') + '<w:r><w:br/></w:r>' + run('line')) +
  paragraph(
    run(words(3)),
    '<w:pBdr><w:top w:val="single" w:sz="8" w:space="4"/><w:bottom w:val="single" w:sz="8" w:space="4"/></w:pBdr><w:shd w:val="clear" w:fill="EEEEEE"/>'
  ) +
  paragraph(run('Kept'), '<w:keepNext/>') +
  paragraph(
    run(words(9)),
    '<w:spacing w:before="120" w:after="120" w:line="360" w:lineRule="auto"/>'
  ) +
  paragraph(
    run('Tracked ') + `<w:ins w:id="1" w:author="A">${run('insertion ')}</w:ins>` + run(words(2))
  );

/** A fixed table of `rows` rows. The cells hold text, two paragraphs, or a block control. */
const TABLE = (rows: number) =>
  '<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblBorders><w:top w:val="single" w:sz="4"/><w:bottom w:val="single" w:sz="4"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders></w:tblPr><w:tblGrid><w:gridCol w:w="2500"/><w:gridCol w:w="2500"/></w:tblGrid>' +
  Array.from({ length: rows }, (_, at) => {
    const cell = (content: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="2500" w:type="dxa"/></w:tcPr>${content}</w:tc>`;
    const second =
      at % 3 === 0
        ? paragraph(run('Two')) + paragraph(run('parts here'))
        : at % 3 === 1
          ? control(paragraph(run('In a block')))
          : paragraph(run('Centered'), '<w:jc w:val="center"/>');
    return `<w:tr>${cell(paragraph(run(`Row ${at} ${words(at % 2)}`)))}${cell(second)}</w:tr>`;
  }).join('') +
  '</w:tbl>';

describe('the box of changed text', () => {
  test('gives the layout of a fresh pass, key by key', () => {
    let seed = 7;
    const pick = (limit: number) => (seed = (seed * 48271) % 2147483647) % limit;
    const editor = new Editor(MIXED);
    const ids = editor.paragraphs();
    let boxed = 0;
    for (let step = 0; step < 240; step += 1) {
      const id = ids[pick(ids.length)]!;
      // Close to the start: every paragraph has that much text, also after deletions.
      if (editor.edit(id, pick(4), step % 3 === 2 ? null : 'a b'[pick(3)]!)) boxed += 1;
      if (step % 6 === 5) editor.check();
      if (step % 40 === 39) {
        editor.pass();
        editor.check();
      }
    }
    expect(boxed).toBeGreaterThan(160);
  });

  test('takes text in every section of a document', () => {
    const mark = (at: number) =>
      `<w:sectPr><w:type w:val="${at % 2 ? 'continuous' : 'nextPage'}"/><w:pgSz w:w="6000" w:h="3200"/><w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="${200 + 100 * at}"/></w:sectPr>`;
    const editor = new Editor(
      [0, 1, 2]
        .map((at) => paragraph(run(`Section ${at} ${words(5)}`)) + paragraph(run('End'), mark(at)))
        .join('') + paragraph(run(words(4)))
    );
    for (const id of editor.paragraphs()) {
      expect(editor.edit(id, 2, 'i')).toBe(true);
      editor.check();
      editor.pass();
      editor.check();
    }
  });

  test('takes text in the cells of a table over several pages', () => {
    let seed = 5;
    const pick = (limit: number) => (seed = (seed * 48271) % 2147483647) % limit;
    const editor = new Editor(paragraph(run('Before.')) + TABLE(30) + paragraph(run('After.')));
    const ids = editor.cellParagraphs();
    expect(editor.shown.pages.length).toBeGreaterThan(2);
    let boxed = 0;
    for (let step = 0; step < 90; step += 1) {
      const id = ids[pick(ids.length)]!;
      if (editor.edit(id, pick(3), step % 3 === 2 ? null : 'ab'[pick(2)]!)) boxed += 1;
      if (step % 5 === 4) editor.check();
      if (step % 30 === 29) {
        editor.pass();
        editor.check();
      }
    }
    expect(boxed).toBeGreaterThan(45);
  });

  test('takes text in the rows at the edges of the pages, with the same lines', () => {
    const rows = Array.from({ length: 24 }, (_, at) => {
      const cell = (text: string) =>
        `<w:tc><w:tcPr><w:tcW w:w="1500" w:type="dxa"/></w:tcPr>${paragraph(run(text))}</w:tc>`;
      return `<w:tr>${cell(`Row ${at}`)}${cell(words(1 + (at % 5)))}</w:tr>`;
    });
    const editor = new Editor(
      paragraph(run('Before.')) +
        `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="1500"/><w:gridCol w:w="1500"/></w:tblGrid>${rows.join('')}</w:tbl>` +
        paragraph(run('After.'))
    );
    const edges = new Set<string>();
    let split = 0;
    for (const page of editor.shown.pages)
      for (const fragment of page.fragments)
        if (fragment.kind === 'table')
          for (const row of [fragment.rows[0]!, fragment.rows.at(-1)!]) {
            if (row.isContinuation) split += 1;
            const [block] = row.cells[0]!.blocks;
            if (block?.kind === 'paragraph' && !row.isContinuation) edges.add(block.paragraphId);
            for (const long of row.cells[1]!.blocks)
              if (long.kind === 'paragraph') edges.add(long.paragraphId);
          }
    expect(editor.shown.pages.length).toBeGreaterThan(3);
    expect(split).toBeGreaterThan(0);
    let [boxed, keys] = [0, 0];
    for (const id of edges)
      for (const [offset, text] of [
        [2, 'x'],
        [1, 'and more words '],
        [3, null],
        [0, 'i'],
      ] as const) {
        keys += 1;
        // A pass has tests of its own. This one starts each key from a layout made from nothing.
        if (editor.edit(id, offset, text)) boxed += 1;
        else editor.restart();
        editor.check();
      }
    expect(boxed).toBeGreaterThan(keys / 3);
    expect(boxed).toBeLessThan(keys);
  });

  test('a key in a cell keeps the other rows and the blocks around the table', () => {
    const editor = new Editor(paragraph(run('Before.')) + TABLE(4) + paragraph(run('After.')));
    const before = editor.shown.pages[0]!.fragments;
    expect(editor.edit(editor.cellParagraphs()[1]!, 1, 'x')).toBe(true);
    const after = editor.shown.pages[0]!.fragments;
    expect(after[0]).toBe(before[0]!);
    const [was, now] = [before[1], after[1]];
    if (was?.kind !== 'table' || now?.kind !== 'table') throw new Error('no table');
    expect(now.rows[0]).not.toBe(was.rows[0]!);
    expect(now.rows.slice(1).every((row, at) => row === was.rows[at + 1])).toBe(true);
    editor.check();
  });

  test('keeps every page and block that does not hold the paragraph', () => {
    const editor = new Editor(MIXED);
    const before = editor.shown;
    const id = editor.paragraphs()[0]!;
    expect(editor.edit(id, 2, 'x')).toBe(true);
    expect(editor.shown.pages.slice(1)).toEqual(before.pages.slice(1));
    for (const [at, page] of before.pages.entries()) {
      if (at > 0) expect(editor.shown.pages[at]).toBe(page);
      for (const [place, fragment] of page.fragments.entries())
        if (fragment.kind !== 'paragraph' || fragment.paragraphId !== id)
          expect(editor.shown.pages[at]!.fragments[place]).toBe(fragment);
    }
  });

  test('a long paragraph is broken again from the edited line', () => {
    const editor = new Editor(paragraph(run(words(40))));
    const id = editor.paragraphs()[0]!;
    const length = 'some words of text '.length * 40;
    editor.edit(id, length - 3, 'a');
    const counts = editedParagraphTestRecorder();
    for (const offset of [length - 2, length - 40, 300, 5]) {
      editor.edit(id, offset, 'b');
      editor.check();
    }
    counts.dispose();
    // The last edit is in the first line, where nothing stays.
    expect(counts.kept).toBeGreaterThan(counts.broken);
  });

  test('a paragraph over two pages changes on both', () => {
    const editor = new Editor(paragraph(run('First.')) + paragraph(run(words(30))));
    const id = editor.paragraphs()[1]!;
    expect(editor.shown.pages.length).toBeGreaterThan(1);
    expect(editor.edit(id, 0, 'i')).toBe(true);
    editor.check();
  });

  const cases: Readonly<Record<KeptPagesRefusal, string | null>> = {
    row: TABLE(1),
    content: paragraph(run('see ') + `<w:fldSimple w:instr=" PAGE ">${run('1')}</w:fldSimple>`),
    'line-kind': paragraph(run('one') + '<w:r><w:br w:type="page"/></w:r>' + run('two')),
    profile: paragraph(run('One line of the page holds this much and no more.')),
    floats: paragraph(run('framed'), '<w:framePr w:w="1500" w:wrap="around" w:hAnchor="margin"/>'),
    columns: paragraph(run('column')) + '<w:sectPr><w:cols w:num="2" w:space="200"/></w:sectPr>',
    // These need a header, a note, a view or a change of properties, which this layout does not have.
    'not-in-flow': null,
    projected: null,
    properties: null,
    references: null,
    view: null,
  };
  for (const [reason, body] of Object.entries(cases))
    if (body)
      test(`goes to a pass: ${reason}`, () => {
        const editor = new Editor(body + paragraph(run('After.')));
        const id = (reason === 'row' ? editor.cellParagraphs() : editor.paragraphs())[0]!;
        expect(editor.edit(id, 1, reason === 'row' ? words(3) : 'wide')).toBe(false);
        expect([...editor.pages.refusals]).toEqual([[reason, 1]] as never);
        editor.check();
      });
});
