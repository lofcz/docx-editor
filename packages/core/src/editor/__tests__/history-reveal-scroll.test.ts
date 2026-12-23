// Undo and redo keep their change in view (issue #2625). A table edit made without a caret in
// the table (`w:tbl`, ECMA-376 Part 1, 17.4.37), such as a border drag, undoes without a jump
// to the caret on another page. Undo of a table deletion does not scroll to the end of the
// restored table when the table is on screen.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { createDocxEditor, type DocxEditorInstance } from '../docx-editor.ts';
import { strToU8, zipSync } from 'fflate';
import { docx } from './paginated-surface-fixtures.ts';
import { paragraphTextFromLayout } from '../../layout/semantic-interaction.ts';
import { wholeTableCellSelection } from '../../layout/semantic-cell-selection.ts';
import { tableColumnDividerResizeTargetFrom } from '../../layout/table-interaction-targets.ts';
import {
  paragraphFragmentsOfBlocks,
  type TableFragmentRecord,
} from '../../layout/semantic-records.ts';
import { setDeferredLayoutForTest } from '../surface-deferred-layout.ts';
import { bodyBlockBands } from '../surface-history-reveal.ts';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const filler = (from: number, count: number) =>
  Array.from({ length: count }, (_, index) => p(`paragraph ${from + index}`)).join('');
const tableRow = (index: number) =>
  `<w:tr><w:tc>${p(`left ${index}`)}</w:tc><w:tc>${p(`right ${index}`)}</w:tc></w:tr>`;
const BODY =
  filler(0, 120) +
  '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  Array.from({ length: 80 }, (_, index) => tableRow(index)).join('') +
  '</w:tbl>' +
  filler(120, 60);

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

/** An editor in a scroll container with stated geometry, as happy-dom reports none. */
function mount(): { editor: DocxEditorInstance; scroller: HTMLElement } {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  Object.defineProperty(scroller, 'clientHeight', { value: 600, configurable: true });
  Object.defineProperty(scroller, 'scrollHeight', { value: 1_000_000, configurable: true });
  let scrollTop = 0;
  Object.defineProperty(scroller, 'scrollTop', {
    get: () => scrollTop,
    set: (next: number) => {
      scrollTop = next;
    },
    configurable: true,
  });
  scroller.scrollTo = ((options: ScrollToOptions) => {
    scrollTop = options.top ?? 0;
  }) as HTMLElement['scrollTo'];
  const editor = createDocxEditor({ container, document: docx(BODY), author: 'Writer' });
  if (!editor.surface) throw new Error('surface failed to mount');
  cleanups.push(() => {
    editor.destroy();
    scroller.remove();
  });
  return { editor, scroller };
}

const scaleOf = (editor: DocxEditorInstance) => editor.getZoom() * (96 / 72);

function paragraph(editor: DocxEditorInstance, text: string): string {
  const surface = editor.surface!;
  const id = surface.session
    .paragraphIds()
    .find((candidate) => paragraphTextFromLayout(surface.layout(), candidate) === text);
  if (!id) throw new Error(`no paragraph ${text}`);
  return id;
}

function caretAt(editor: DocxEditorInstance, text: string): void {
  const caret = { paragraphId: paragraph(editor, text), offset: 0 };
  editor.surface!.setSelection({ anchor: caret, head: caret });
  editor.focus();
}

/** Scroll so the band of the paragraph `text` is near the top of the view. */
function scrollTo(editor: DocxEditorInstance, scroller: HTMLElement, text: string): number {
  const band = bodyBlockBands(editor.surface!.layout(), paragraph(editor, text)).at(0)!;
  scroller.scrollTop = Math.max(0, Math.round(band.top * scaleOf(editor)) - 100);
  return scroller.scrollTop;
}

function tableFragments(editor: DocxEditorInstance): TableFragmentRecord[] {
  return editor
    .surface!.layout()
    .pages.flatMap((page) => page.fragments)
    .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table');
}

test('undo of a border drag keeps the table in view when the caret is elsewhere', () => {
  const { editor, scroller } = mount();
  caretAt(editor, 'paragraph 0');
  expect(scroller.scrollTop).toBe(0);
  // The view is in the middle of the table, which runs over several pages.
  const fragment = tableFragments(editor)[1]!;
  const row = fragment.rows.find((candidate) => !candidate.isHeaderRepeat)!;
  const text = paragraphTextFromLayout(
    editor.surface!.layout(),
    (row.cells[0]!.blocks[0] as { paragraphId: string }).paragraphId
  );
  const viewTop = scrollTo(editor, scroller, text);
  const target = tableColumnDividerResizeTargetFrom(
    editor.surface!.layout().revision,
    { table: fragment, row, rowIndex: fragment.rows.indexOf(row) },
    row.cells[0]!.gridColumnId!,
    row.cells[1]!.gridColumnId!
  );
  expect(
    editor.exec({
      type: 'commitTableColumnDividerResize',
      target,
      leftWidthTwips: 2000,
      rightWidthTwips: 4000,
    }).ok
  ).toBe(true);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(scroller.scrollTop).toBe(viewTop);
  expect(editor.exec({ type: 'redo' }).ok).toBe(true);
  expect(scroller.scrollTop).toBe(viewTop);
});

test('undo of a table deletion keeps the view where the table starts', () => {
  const { editor, scroller } = mount();
  caretAt(editor, 'left 0');
  const viewTop = scrollTo(editor, scroller, 'left 0');
  const tableId = tableFragments(editor)[0]!.tableId;
  editor.surface!.setCellSelection(wholeTableCellSelection(editor.surface!.layout(), tableId)!);
  expect(editor.exec({ type: 'deleteTable' }).ok).toBe(true);
  scroller.scrollTop = viewTop;
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(tableFragments(editor).length).toBeGreaterThan(1);
  expect(scroller.scrollTop).toBe(viewTop);
});

test('undo and redo of an edit that a host made elsewhere show the edit, not the caret', () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  caretAt(editor, 'paragraph 0');
  const id = paragraph(editor, 'paragraph 150');
  const write = () =>
    surface.applyAutomationOps(
      () => [{ op: 'insertText', paragraphId: id, offset: 0, text: 'new ' }],
      { kind: 'body' },
      undefined,
      false,
      (selection) => selection
    );
  expect(write().committed).toBe(true);
  const place = { paragraphId: id, offset: 0 };
  surface.noteEditPlace({ partName: surface.session.part().name, before: place, after: place });
  const band = bodyBlockBands(surface.layout(), id)[0]!.top * scaleOf(editor);
  const shown = () => scroller.scrollTop < band && band < scroller.scrollTop + 600;
  scroller.scrollTop = 0;
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(shown()).toBe(true);
  scroller.scrollTop = 0;
  expect(editor.exec({ type: 'redo' }).ok).toBe(true);
  expect(shown()).toBe(true);
  // In view already: the page does not move.
  const top = scroller.scrollTop - 40;
  scroller.scrollTop = top;
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(scroller.scrollTop).toBe(top);
});

test('undo still brings an edit on another page into view', () => {
  const { editor, scroller } = mount();
  caretAt(editor, 'paragraph 0');
  editor.surface!.type('x');
  scrollTo(editor, scroller, 'paragraph 150');
  const away = scroller.scrollTop;
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(scroller.scrollTop).toBeLessThan(away);
  expect(scroller.scrollTop).toBeLessThan(600);
});

test('undo and redo of an edit on another page paint once, where the view ends', () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  caretAt(editor, 'paragraph 0');
  surface.type('x');
  const paints: { top: number; pages: string[] }[] = [];
  surface.observePaint({
    afterPaint: ({ pagesLayer }) =>
      void paints.push({
        top: scroller.scrollTop,
        pages: [...pagesLayer.querySelectorAll<HTMLElement>('[data-materialized="true"]')].map(
          (sheet) => sheet.dataset.pageIndex!
        ),
      }),
  });
  for (const step of ['undo', 'redo'] as const) {
    scrollTo(editor, scroller, 'paragraph 150');
    paints.length = 0;
    expect(editor.exec({ type: step }).ok).toBe(true);
    expect(paints).toHaveLength(1);
    expect(paints[0]!.top).toBe(scroller.scrollTop);
    expect(paints[0]!.top).toBeLessThan(600);
    expect(paints[0]!.pages[0]).toBe('0');
    expect(paints[0]!.pages.length).toBeLessThan(4);
  }
});

test('a large paste paints no sheets where the view was once its caret has a page', async () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  caretAt(editor, 'paragraph 0');
  const before = surface.layout().pages.length;
  const pagesLayer = surface.hostElement().querySelector<HTMLElement>('.docx-pages')!;
  const carets = () => pagesLayer.querySelectorAll('[data-docx-caret]').length;
  expect([carets(), pagesLayer.style.caretColor]).toEqual([1, 'transparent']);
  // `caret-color` is inherited: a change on the pages layer restyles every element below it.
  const colours = new Set<string>();
  const watch = new MutationObserver(() => colours.add(pagesLayer.style.caretColor));
  watch.observe(pagesLayer, { attributes: true, attributeFilter: ['style'] });
  const paints: { top: number; pages: number; built: number[] }[] = [];
  surface.observePaint({
    afterPaint: ({ pagesLayer, layout }) =>
      void paints.push({
        top: scroller.scrollTop,
        pages: layout.pages.length,
        // A sheet that rests stands there from before. No paint touches it.
        built: [
          ...pagesLayer.querySelectorAll<HTMLElement>(
            '[data-materialized="true"]:not([data-docx-rests])'
          ),
        ].map((sheet) => Number(sheet.dataset.pageIndex)),
      }),
  });
  const restore = setDeferredLayoutForTest(1, 0);
  try {
    const text = Array.from({ length: 900 }, (_, index) => `pasted ${index}`).join('\n');
    // The observer heard of the sheets that stand already.
    paints.length = 0;
    expect(surface.pasteRich(text, null)).toBe(true);
    // The pages in view stand first, and the caret is not on one of them.
    expect(paints.at(-1)!.top).toBe(0);
    // The view is about to leave, so the sheet below it is not built for it.
    expect(paints.at(-1)!.built).toEqual([0]);
    // No caret at the old place, neither ours nor the browser's.
    expect([carets(), pagesLayer.style.caretColor]).toEqual([0, 'transparent']);
    for (let turn = 0; turn < 2000 && surface.layout().pages.length < before + 10; turn += 1)
      await new Promise((resolve) => setTimeout(resolve, 1));
  } finally {
    restore();
  }
  watch.disconnect();
  expect([...colours].filter((colour) => colour !== 'transparent')).toEqual([]);
  expect(carets()).toBe(1);
  const whole = surface.layout().pages.length;
  expect(whole).toBeGreaterThan(before + 10);
  expect(scroller.scrollTop).toBeGreaterThan(600);
  expect(paints.filter(({ top }) => top === 0).every(({ built }) => built.length === 1)).toBe(true);
  const after = paints.filter(({ pages }) => pages === whole);
  expect(after[0]!.top).toBe(scroller.scrollTop);
  expect(Math.min(...after[0]!.built)).toBeGreaterThan(2);
});

test('a large paste leaves the next sheet as it is, and the undo finds it', async () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  const layer = surface.hostElement().querySelector<HTMLElement>('.docx-pages')!;
  const pages = surface.layout().pages;
  // The caret at the end of a sheet, and the view on that end and the start of the next one.
  const last = paragraphFragmentsOfBlocks(pages[1]!.fragments).at(-1)!;
  const caret = { paragraphId: last.paragraphId, offset: last.range.end };
  surface.setSelection({ anchor: caret, head: caret });
  editor.focus();
  scroller.scrollTop = Math.round(pages[2]!.box.y * scaleOf(editor)) - 200;
  scroller.dispatchEvent(new Event('scroll'));
  const sheets = (index: number) => [
    ...layer.querySelectorAll<HTMLElement>(`[data-page-index="${index}"]`),
  ];
  const before = paragraphFragmentsOfBlocks(surface.layout().pages[2]!.fragments).length;
  while (sheets(2)[0]?.querySelectorAll('.docx-paragraph-fragment').length !== before)
    await new Promise((resolve) => setTimeout(resolve, 1));
  const top = scroller.scrollTop;
  const sheet = sheets(2)[0]!;
  const elements = [...sheet.querySelectorAll('*')];
  // The first pass ends after the two sheets in view.
  const restore = setDeferredLayoutForTest(3, 0);
  const front = () => [...layer.querySelectorAll<HTMLElement>('[data-docx-in-front]')];
  try {
    const text = Array.from({ length: 900 }, (_, index) => `pasted ${index}`).join('\n');
    expect(surface.pasteRich(text, null)).toBe(true);
    // The new text shows at once, in front of the sheet that keeps its own.
    expect(scroller.scrollTop).toBe(top);
    expect(front()).toHaveLength(1);
    expect(front()[0]!.textContent).toMatch(/^pasted \d/);
    expect(front()[0]!.style.top).toBe(sheet.style.top);
    expect(layer.lastElementChild).toBe(front()[0]!);
    expect(sheets(2)).toEqual([sheet]);
    expect([...sheet.querySelectorAll('*')]).toEqual(elements);
    while (surface.hostElement().hasAttribute('data-docx-layout-pending'))
      await new Promise((resolve) => setTimeout(resolve, 1));
  } finally {
    restore();
  }
  // The view is at the caret now, and only the old sheet is left, at rest.
  expect(scroller.scrollTop).toBeGreaterThan(top + 5000);
  expect(front()).toEqual([]);
  expect(sheets(2)).toEqual([sheet]);
  expect(sheet.hasAttribute('data-docx-rests')).toBe(true);
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(surface.layout().pages).toHaveLength(pages.length);
  expect(sheets(2)).toEqual([sheet]);
  expect(sheet.hasAttribute('data-docx-rests')).toBe(false);
  expect(sheet.hasAttribute('data-docx-unfinished')).toBe(false);
  expect([...sheet.querySelectorAll('*')]).toEqual(elements);
});

test('the height of an undone document waits for the paint, unless the view needs it', () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  const layer = surface.hostElement().querySelector<HTMLElement>('.docx-pages')!;
  const height = () => Number.parseFloat(layer.style.height);
  Object.defineProperty(layer, 'offsetHeight', { get: height, configurable: true });
  const short = height();
  // Every page of the paste is laid out in its key.
  cleanups.push(setDeferredLayoutForTest(Number.MAX_SAFE_INTEGER));
  /** The height of the pages at each scroll. */
  const heights: number[] = [];
  let top = scroller.scrollTop;
  Object.defineProperty(scroller, 'scrollTop', {
    get: () => top,
    set: (next: number) => {
      top = next;
      heights.push(height());
    },
    configurable: true,
  });
  const pasteAt = (text: string) => {
    caretAt(editor, text);
    heights.length = 0;
    const lines = Array.from({ length: 900 }, (_, index) => `pasted ${index}`).join('\n');
    expect(surface.pasteRich(lines, null)).toBe(true);
  };
  // The view goes beyond the end of the old document, so the browser has to know the new one.
  pasteAt('paragraph 60');
  const long = height();
  expect(long).toBeGreaterThan(short);
  expect(heights).toEqual([long]);
  // The way back is inside both.
  heights.length = 0;
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(heights).toEqual([long]);
  expect(height()).toBe(short);
});

test('a redo whose caret has no page yet keeps it, and shows it when the page comes', async () => {
  const { editor, scroller } = mount();
  const surface = editor.surface!;
  caretAt(editor, 'paragraph 0');
  const pagesOpen = () => surface.hostElement().hasAttribute('data-docx-layout-pending');
  const settled = async (): Promise<void> => {
    while (pagesOpen()) await new Promise((resolve) => setTimeout(resolve, 1));
  };
  const restore = setDeferredLayoutForTest(1, 0);
  try {
    for (const name of ['first', 'second']) {
      const text = Array.from({ length: 900 }, (_, index) => `${name} ${index}`).join('\n');
      expect(surface.pasteRich(text, null)).toBe(true);
      await settled();
    }
    const pasted = scroller.scrollTop;
    const caret = surface.state().selection;
    for (const step of ['undo', 'undo', 'redo'] as const) {
      expect(editor.exec({ type: step }).ok).toBe(true);
      await settled();
    }
    expect(scroller.scrollTop).toBeLessThan(pasted);
    // The document had the pages of the first redo a moment ago. These have to be filled.
    expect(editor.exec({ type: 'redo' }).ok).toBe(true);
    expect(pagesOpen()).toBe(true);
    expect(surface.state().selection).toEqual(caret);
    await settled();
    expect(scroller.scrollTop).toBe(pasted);
  } finally {
    restore();
  }
});

test('undo of typing far down a long table follows the caret there', () => {
  const { editor, scroller } = mount();
  caretAt(editor, 'left 79');
  editor.surface!.type('x');
  const viewTop = scrollTo(editor, scroller, 'left 0');
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  const band = bodyBlockBands(editor.surface!.layout(), paragraph(editor, 'left 79')).at(-1)!;
  const bottom = (band.top + band.height) * scaleOf(editor);
  expect(scroller.scrollTop).toBeGreaterThan(viewTop);
  expect(scroller.scrollTop + 600).toBeGreaterThan(bottom - 200);
});

/** A body table, and a footnote to hold the caret while the table changes. */
function noteAndTableDocx(): Uint8Array {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
  const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const body =
    '<w:p><w:r><w:t>alpha</w:t></w:r><w:r><w:footnoteReference w:id="1"/></w:r></w:p>' +
    '<w:tbl><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    tableRow(0) +
    '</w:tbl>' +
    p('beta');
  const notes =
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>' +
    '<w:footnote w:id="1"><w:p><w:r><w:footnoteRef/><w:t>NOTE</w:t></w:r></w:p></w:footnote>';
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body}<w:sectPr/></w:body></w:document>`
    ),
    'word/footnotes.xml': strToU8(`<w:footnotes xmlns:w="${W}">${notes}</w:footnotes>`),
  });
}

// A table command plans against the active story, so a body table edit from an open note is
// refused; the table caret of the history never crosses into another part.
test('a body table edit from an open note is refused and keeps the note caret', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: noteAndTableDocx(), author: 'Writer' });
  cleanups.push(() => {
    editor.destroy();
    container.remove();
  });
  const surface = editor.surface!;
  const fragment = tableFragments(editor)[0]!;
  const row = fragment.rows[0]!;
  expect(surface.enterNote('footnote:1')).toBe(true);
  const before = (surface as unknown as { state(): { selection: unknown } }).state().selection;
  const target = tableColumnDividerResizeTargetFrom(
    surface.layout().revision,
    { table: fragment, row, rowIndex: 0 },
    row.cells[0]!.gridColumnId!,
    row.cells[1]!.gridColumnId!
  );
  expect(
    editor.exec({
      type: 'commitTableColumnDividerResize',
      target,
      leftWidthTwips: 2000,
      rightWidthTwips: 4000,
    }).ok
  ).toBe(false);
  expect((surface as unknown as { state(): { selection: unknown } }).state().selection).toEqual(
    before
  );
});
