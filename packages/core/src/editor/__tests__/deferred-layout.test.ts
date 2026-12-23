// An edit that moves many pages lays out the pages after the screen in the background.
//
// The commit publishes the pages the reader can see with the previous layout's pages after
// them, then finishes the same pass in short tasks. The oracle is a cold mount of the saved
// document: once the background pass ends, every page must match it. A second edit while the
// pass is still running drops the outdated pass and must also end on the cold layout, as must
// undo and a save in between.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { zipSync, strToU8 } from 'fflate';
import type { BlockFragmentRecord } from '../../layout/semantic-records.ts';
import { docx as makeDocx } from './paginated-surface-fixtures.ts';
import { createDocxEditor } from '../docx-editor.ts';
import { mountPaginatedSurface, type PaginatedSurface } from '../paginated-surface.ts';
import { createDeferredLayout, setDeferredLayoutForTest } from '../surface-deferred-layout.ts';
import { hostTimers } from '../host-realm.ts';
import { createWriterRest } from '../writer-rest.ts';
import type { SemanticLayout } from '../../layout/semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument';

function docx(): Uint8Array {
  const paragraphs: string[] = [];
  for (let index = 0; index < 900; index += 1) {
    paragraphs.push(`<w:p><w:r><w:t>Paragraph ${index}</w:t></w:r></w:p>`);
  }
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr/></w:body></w:document>`
    ),
  });
}

const NUMBERING_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering';

/** One numbered list. */
function numberedDocx(): Uint8Array {
  const items = Array.from(
    { length: 1100 },
    (_, at) =>
      '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr></w:pPr>' +
      `<w:r><w:t>Item ${at}</w:t></w:r></w:p>`
  );
  const main = 'application/vnd.openxmlformats-officedocument.wordprocessingml';
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${main}.document.main+xml"/>` +
        `<Override PartName="/word/numbering.xml" ContentType="${main}.numbering+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId2" Type="${NUMBERING_REL}" Target="numbering.xml"/></Relationships>`
    ),
    'word/numbering.xml': strToU8(
      `<w:numbering xmlns:w="${W}"><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>` +
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${items.join('')}<w:sectPr/></w:body></w:document>`
    ),
  });
}

const FN_REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/footnotes';

/** Several sections, with a footnote every 40 paragraphs. */
function sectionsAndNotesDocx(sections = true): Uint8Array {
  const paragraphs: string[] = [];
  const notes: string[] = [
    '<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>',
    '<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>',
  ];
  for (let index = 0; index < 900; index += 1) {
    const note = index % 40 === 5 ? notes.length - 1 : 0;
    if (note > 0) {
      notes.push(
        `<w:footnote w:id="${note}"><w:p><w:r><w:t>Note ${note} for paragraph ${index}</w:t></w:r></w:p></w:footnote>`
      );
    }
    const reference =
      note > 0
        ? `<w:r><w:rPr><w:vertAlign w:val="superscript"/></w:rPr><w:footnoteReference w:id="${note}"/></w:r>`
        : '';
    const sectionEnd =
      sections && index % 300 === 299 && index < 899 ? '<w:pPr><w:sectPr/></w:pPr>' : '';
    paragraphs.push(`<w:p>${sectionEnd}<w:r><w:t>Paragraph ${index}</w:t></w:r>${reference}</w:p>`);
  }
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId2" Type="${FN_REL}" Target="footnotes.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}"><w:body>${paragraphs.join('')}<w:sectPr/></w:body></w:document>`
    ),
    'word/footnotes.xml': strToU8(`<w:footnotes xmlns:w="${W}">${notes.join('')}</w:footnotes>`),
  });
}

/** Each page's lines as `page|text|y`, in reading order. */
function linesOf(surface: PaginatedSurface): string[] {
  const out: string[] = [];
  const visit = (blocks: readonly BlockFragmentRecord[], page: number): void => {
    for (const block of blocks) {
      if (block.kind === 'table') continue;
      for (const line of block.lines) {
        out.push(`${page}|${line.spans.map((span) => span.text).join('')}|${line.box.y}`);
      }
    }
  };
  surface.layout().pages.forEach((page, index) => {
    visit(page.fragments, index);
    const notes = page.footnotes?.notes ?? [];
    if (notes.length > 0) out.push(`${index}|notes|${notes.length}`);
  });
  return out;
}

function mount(bytes: Uint8Array): {
  surface: PaginatedSurface;
  container: HTMLElement;
  dispose(): void;
} {
  const container = document.createElement('div');
  document.body.append(container);
  const opened = mountPaginatedSurface(container, bytes);
  if (!opened.ok) throw new Error(opened.reason);
  return {
    surface: opened.surface,
    container,
    dispose() {
      opened.surface.destroy();
      container.remove();
    },
  };
}

function coldLines(surface: PaginatedSurface): string[] {
  const cold = mount(surface.session.save());
  try {
    return linesOf(cold.surface);
  } finally {
    cold.dispose();
  }
}

function splitFirst(surface: PaginatedSurface, offset = 4): void {
  const first = surface.session.paragraphIds()[0]!;
  surface.setSelection({
    anchor: { paragraphId: first, offset },
    head: { paragraphId: first, offset },
  });
  surface.splitParagraph();
}

/** Wait until the background pass publishes, then return the lines. */
async function settled(surface: PaginatedSurface, expected: string[]): Promise<string[]> {
  const until = Date.now() + 10_000;
  while (Date.now() < until) {
    const lines = linesOf(surface);
    if (lines.length === expected.length && lines.join('\n') === expected.join('\n')) return lines;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
  return linesOf(surface);
}

describe('pages after the screen finish in the background', () => {
  let restore: () => void = () => undefined;
  beforeEach(() => {
    restore = setDeferredLayoutForTest(1, 0);
  });
  afterEach(() => restore());

  test('a table can show its first completed pages before its last row', async () => {
    const row = (i: number) =>
      `<w:tr><w:tc><w:p><w:r><w:t>Item ${i}</w:t></w:r></w:p></w:tc></w:tr>`;
    const content =
      '<w:p><w:r><w:t>First</w:t></w:r></w:p>' +
      '<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
      Array.from({ length: 600 }, (_, i) => row(i)).join('') +
      '</w:tbl><w:p><w:r><w:t>Last</w:t></w:r></w:p><w:sectPr/>';
    const { surface, container, dispose } = mount(makeDocx(content));
    try {
      expect(surface.layout().pages.length).toBeGreaterThan(10);
      splitFirst(surface, 2);
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
      const pages = (view: PaginatedSurface) =>
        view
          .layout()
          .pages.map((page) =>
            page.fragments.map((f) =>
              f.kind === 'table'
                ? f.rows.length
                : f.lines.map((l) => l.spans.map((s) => s.text).join('')).join('')
            )
          );
      const cold = mount(surface.session.save());
      try {
        const expected = pages(cold.surface);
        expect(pages(surface)[0]).toEqual(expected[0]);
        await settled(surface, linesOf(cold.surface));
        expect(pages(surface)).toEqual(expected);
        surface.undo();
        expect(surface.session.bodyText().startsWith('First\nItem 0')).toBe(true);
      } finally {
        cold.dispose();
      }
    } finally {
      dispose();
    }
  }, 15000);

  test('an edit that moves every later page ends on the cold layout', async () => {
    const { surface, dispose } = mount(docx());
    try {
      expect(surface.layout().pages.length).toBeGreaterThan(12);
      splitFirst(surface);
      const interim = linesOf(surface);
      const cold = coldLines(surface);
      // The commit left the later pages to the background: they still show the old flow.
      expect(interim).not.toEqual(cold);
      expect(interim.slice(0, 10)).toEqual(cold.slice(0, 10));
      expect(await settled(surface, cold)).toEqual(cold);
    } finally {
      dispose();
    }
  });

  test('the pages shown first are not made again, and count the pages as before', async () => {
    const { surface, container, dispose } = mount(docx());
    try {
      // This one opens another page. The next leaves their number.
      splitFirst(surface);
      expect(await settled(surface, coldLines(surface))).not.toEqual([]);
      const before = surface.publishedLayout().pages;
      splitFirst(surface);
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
      const shown = surface.publishedLayout().pages;
      expect(shown[0]!.pageFieldSource?.sectionPageCount).toBe(before.length);
      const cold = coldLines(surface);
      expect(await settled(surface, cold)).toEqual(cold);
      const after = surface.publishedLayout().pages;
      expect(after.length).toBe(before.length);
      expect(after[0] === shown[0]).toBe(true);
      expect(after.at(-1) === shown.at(-1)).toBe(false);
      // The way back and forth has these pages already, so nothing is left for later.
      for (const [step, pages] of [
        [() => surface.undo(), before],
        [() => surface.redo(), after],
      ] as const) {
        step();
        expect(container.hasAttribute('data-docx-layout-pending')).toBe(false);
        const now = surface.publishedLayout().pages;
        expect(now.length).toBe(pages.length);
        expect(now.every((page, index) => page === pages[index])).toBe(true);
        expect(linesOf(surface)).toEqual(coldLines(surface));
      }
    } finally {
      dispose();
    }
  });

  test('a letter after an Enter needs no pass, and the pages below follow it once', async () => {
    const { surface, container, dispose } = mount(docx());
    try {
      splitFirst(surface);
      const first = surface.session.paragraphIds()[1]!;
      for (const [at, key] of ['a', 'b', 'c'].entries()) {
        const { pages } = surface.publishedLayout();
        surface.setSelection({
          anchor: { paragraphId: first, offset: at },
          head: { paragraphId: first, offset: at },
        });
        surface.type(key);
        expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
        // Only the page of the letter is another one.
        const shown = surface.publishedLayout().pages;
        expect(shown.filter((page, index) => page !== pages[index])).toHaveLength(1);
      }
      expect(linesOf(surface)[1]).toStartWith('0|abc');
      splitFirst(surface, 1);
      surface.undo();
      const cold = coldLines(surface);
      expect(await settled(surface, cold)).toEqual(cold);
    } finally {
      dispose();
    }
  });

  test('any order of keys, undo and pauses ends on the cold layout', async () => {
    for (let seed = 1; seed <= 3; seed += 1) {
      let state = seed * 7919;
      const random = (below: number) => {
        state = (state * 48271) % 2147483647;
        return state % below;
      };
      const { surface, dispose } = mount(docx());
      try {
        for (let step = 0; step < 24; step += 1) {
          const paragraphId = surface.session.paragraphIds()[random(60)]!;
          const position = { paragraphId, offset: random(3) };
          surface.setSelection({ anchor: position, head: position });
          const way = random(7);
          if (way < 2) surface.splitParagraph();
          else if (way < 4)
            surface.type(way === 2 ? 'x' : 'many more words on this line '.repeat(3));
          else if (way === 4) surface.deleteBackward();
          else if (way === 5) surface.undo();
          else surface.redo();
          if (random(8) === 0) await new Promise((resolve) => setTimeout(resolve, 340));
        }
        const cold = coldLines(surface);
        expect(await settled(surface, cold)).toEqual(cold);
      } finally {
        dispose();
      }
    }
  }, 60_000);

  test('the numbers in view are right after each key, and all of them after a pause', async () => {
    let state = 77;
    const random = (below: number) => (state = (state * 48271) % 2147483647) % below;
    const { surface, dispose } = mount(numberedDocx());
    const markers = (of: PaginatedSurface, count: number): string[] =>
      of
        .layout()
        .pages.slice(0, count)
        .flatMap(({ fragments }) => fragments)
        .map((block) =>
          block.kind === 'paragraph'
            ? `${block.marker?.text} ${block.lines[0]?.spans.map(({ text }) => text).join('')}`
            : ''
        );
    try {
      let deferred = 0;
      for (let step = 0; step < 24; step += 1) {
        const ids = surface.session.paragraphIds();
        const way = random(7);
        // At the start of an item Backspace takes its number away.
        const position = { paragraphId: ids[random(12)]!, offset: way === 6 ? 0 : 1 };
        surface.setSelection({ anchor: position, head: position });
        if (way < 3) surface.splitParagraph();
        else if (way === 3) surface.type('x');
        else if (way === 4) surface.undo();
        else if (way === 6) surface.deleteBackward();
        else surface.type('many more words on this line '.repeat(9));
        const cold = mount(surface.session.save());
        try {
          expect(markers(surface, 2)).toEqual(markers(cold.surface, 2));
          if (markers(surface, 99).join() !== markers(cold.surface, 99).join()) deferred += 1;
          if (random(6) > 0) continue;
          await settled(surface, linesOf(cold.surface));
          expect(markers(surface, 99)).toEqual(markers(cold.surface, 99));
        } finally {
          cold.dispose();
        }
      }
      expect(deferred).toBeGreaterThan(5);
    } finally {
      dispose();
    }
  }, 60_000);

  test('a host hears the page total the background pass moves', async () => {
    // The commit reports its own layout. The later pages the pass adds move no revision and
    // no caret, so without their own signal a page counter kept the earlier total.
    const editor = createDocxEditor({ document: docx() });
    const container = document.createElement('div');
    document.body.append(container);
    editor.attach(container);
    const surface = editor.surface!;
    const before = surface.layout().pages.length;
    const totals: number[] = [];
    const record = () => totals.push(editor.snapshot().page.total);
    const offs = [editor.on('change', record), editor.on('selectionChange', record)];
    try {
      // Enough new paragraphs at the top to push the last page over.
      for (let i = 0; i < 60; i += 1) splitFirst(surface, 1);
      await settled(surface, coldLines(surface));
      await new Promise((resolve) => setTimeout(resolve, 20));
      const after = surface.layout().pages.length;
      expect(after).not.toBe(before);
      expect(totals.at(-1)).toBe(after);
    } finally {
      for (const off of offs) off();
      editor.destroy();
      container.remove();
    }
  });

  test('the container is marked while later pages still show the previous layout', async () => {
    const { surface, container, dispose } = mount(docx());
    try {
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(false);
      splitFirst(surface);
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
      await settled(surface, coldLines(surface));
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(false);
    } finally {
      dispose();
    }
  });

  test('a second edit during the pass drops it and still ends on the cold layout', async () => {
    const { surface, dispose } = mount(docx());
    try {
      splitFirst(surface);
      splitFirst(surface, 2);
      const cold = coldLines(surface);
      expect(await settled(surface, cold)).toEqual(cold);

      surface.undo();
      surface.undo();
      const reverted = coldLines(surface);
      expect(await settled(surface, reverted)).toEqual(reverted);
    } finally {
      dispose();
    }
  });

  for (const sections of [true, false])
    test(`with ${sections ? 'sections and ' : ''}footnotes, a second edit drops the pass and still ends cold`, async () => {
      const { surface, container, dispose } = mount(sectionsAndNotesDocx(sections));
      try {
        const opened = linesOf(surface);
        expect(opened.some((line) => line.includes('|notes|'))).toBe(true);
        splitFirst(surface);
        // Deferred: the second edit below drops this pass instead of finishing it.
        expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
        splitFirst(surface, 2);
        const cold = coldLines(surface);
        expect(await settled(surface, cold)).toEqual(cold);

        splitFirst(surface, 3);
        surface.undo();
        surface.undo();
        surface.undo();
        expect(await settled(surface, opened)).toEqual(opened);
      } finally {
        dispose();
      }
    });

  test('a pass reports its layout time once, background slices included, when it ends', async () => {
    const container = document.createElement('div');
    document.body.append(container);
    const layouts: number[] = [];
    const opened = mountPaginatedSurface(container, docx(), {
      onTiming: (phase, ms) => void (phase === 'layout' && layouts.push(ms)),
    });
    if (!opened.ok) throw new Error(opened.reason);
    const { surface } = opened;
    try {
      // The opening layout is the open's own duration, not an edit's.
      expect(layouts).toEqual([]);
      splitFirst(surface);
      expect(layouts).toEqual([]);
      await settled(surface, coldLines(surface));
      expect(layouts).toHaveLength(1);
      expect(layouts[0]).toBeGreaterThan(0);

      // A second edit replaces a running pass: the replaced work joins the pass that ends, so
      // two edits report one pass.
      splitFirst(surface);
      splitFirst(surface, 2);
      await settled(surface, coldLines(surface));
      expect(layouts).toHaveLength(2);
    } finally {
      surface.destroy();
      container.remove();
    }
  });

  test('a save during the pass writes the edited document', () => {
    const { surface, dispose } = mount(docx());
    try {
      splitFirst(surface);
      const saved = mount(surface.session.save());
      try {
        expect(saved.surface.session.paragraphIds().length).toBe(901);
      } finally {
        saved.dispose();
      }
    } finally {
      dispose();
    }
  });
});

describe('layout timing never changes when a pass defers', () => {
  test('a pass after a replaced one keeps its full foreground budget', () => {
    const restore = setDeferredLayoutForTest(1, 40);
    let time = 0;
    const page = {} as SemanticLayout['pages'][number];
    const previous = { pages: Array.from({ length: 100 }, () => page) } as SemanticLayout;
    const reported: number[] = [];
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => previous,
      revision: () => 1,
      publish: () => {},
      snapshot: () => () => {},
      passTimed: (ms) => void reported.push(ms),
    });
    /** One page per 10 ms; the pass defers once its budget is spent. */
    function* steps(): Generator<
      { pages: readonly unknown[]; finalize: () => SemanticLayout },
      SemanticLayout,
      void
    > {
      for (let pages = 1; pages <= 50; pages += 1) {
        time += 10;
        yield {
          pages: new Array(pages).fill(page),
          finalize: () => ({ pages: [] }) as unknown as SemanticLayout,
        };
      }
      return previous;
    }
    try {
      const deferredAt: number[] = [];
      for (let pass = 0; pass < 2; pass += 1) {
        const began = time;
        deferred.abandon();
        deferred.run(steps() as never, 1);
        deferredAt.push(time - began);
      }
      // Both passes ran their whole 40 ms budget before handing pages to the background.
      expect(deferredAt).toEqual([40, 40]);
      deferred.finish();
      // One report: the replaced pass's 40 ms joined the pass that ended.
      expect(reported).toEqual([40 + 40 + 460]);
    } finally {
      deferred.cancel();
      restore();
    }
  });
});

describe('a pass that cannot be put back', () => {
  test('a newer edit wraps it up, then finishes it instead of restoring the session', () => {
    const restore = setDeferredLayoutForTest(1, 40);
    let time = 0;
    const page = {} as SemanticLayout['pages'][number];
    const previous = { pages: Array.from({ length: 100 }, () => page) } as SemanticLayout;
    const published: SemanticLayout[] = [];
    let restored = 0;
    let wrappedUp = false;
    let stepsAfterWrapUp = 0;
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => previous,
      revision: () => 1,
      publish: (layout) => void published.push(layout),
      snapshot: () => () => void (restored += 1),
    });
    const finished = { pages: [] } as unknown as SemanticLayout;
    /** Reports a page per 10 ms until wrapped up, then ends. */
    function* steps(): Generator<
      {
        pages: readonly unknown[];
        finalize: () => SemanticLayout;
        restorable: false;
        wrapUp: () => void;
      },
      SemanticLayout,
      void
    > {
      for (let pages = 1; pages <= 50; pages += 1) {
        if (wrappedUp) {
          stepsAfterWrapUp += 1;
          break;
        }
        time += 10;
        yield {
          pages: new Array(pages).fill(page),
          finalize: () => ({ pages: [] }) as unknown as SemanticLayout,
          restorable: false,
          wrapUp: () => void (wrappedUp = true),
        };
      }
      return finished;
    }
    try {
      deferred.run(steps() as never, 1);
      expect(deferred.pending()).toBe(true);
      deferred.abandon();
      expect(wrappedUp).toBe(true);
      expect(stepsAfterWrapUp).toBe(1);
      expect(restored).toBe(0);
      expect(published).toEqual([finished]);
      expect(deferred.pending()).toBe(false);
    } finally {
      deferred.cancel();
      restore();
    }
  });
});

describe('a view that goes to a caret with an open page', () => {
  /** The pages of the frame that a pass of one page in 10 ms gives, and the time it took. */
  function firstFrame(caretPage: number, viewFollows: boolean) {
    const { surface, dispose } = mount(docx());
    const { pages } = surface.layout();
    dispose();
    expect(pages.length).toBeGreaterThan(18);
    const block = pages[caretPage]!.fragments[1]!;
    if (block.kind !== 'paragraph') throw new Error('Expected text');
    let time = 0;
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => ({ pages: pages.slice(0, 1), revision: 1 }),
      caret: () => ({ paragraphId: block.paragraphId, offset: 0 }),
      viewFollows: () => viewFollows,
      revision: () => 1,
      rest: createWriterRest(hostTimers(() => null)),
      publish: () => {},
      snapshot: () => () => {},
    });
    function* pass(): Generator<unknown, SemanticLayout, void> {
      for (let count = 1; count <= pages.length; count += 1) {
        time += 10;
        yield {
          pages: pages.slice(0, count),
          finalize: (shown: SemanticLayout['pages']) => ({ pages: shown, revision: 1 }),
          coversView: true,
          open: 20,
        };
      }
      return { pages, revision: 1 };
    }
    try {
      const shown = deferred.run(pass() as never, 1).pages.length;
      return { shown, time, rests: deferred.resting() };
    } finally {
      deferred.cancel();
    }
  }

  test('shows the caret in its first frame, with the page below it', () => {
    expect(firstFrame(6, true)).toEqual({ shown: 8, time: 80, rests: false });
  });

  test('shows the text where the view is when the caret takes longer', () => {
    expect(firstFrame(15, true)).toEqual({ shown: 12, time: 120, rests: false });
  });

  test('waits for no caret that it does not follow', () => {
    expect(firstFrame(6, false)).toEqual({ shown: 4, time: 40, rests: false });
  });

  test('leaves the pages below a caret that stands at once', () => {
    expect(firstFrame(1, true)).toEqual({ shown: 2, time: 20, rests: true });
  });
});

describe('the pages below the view', () => {
  const page = {} as SemanticLayout['pages'][number];
  const layoutOf = (count: number) =>
    ({
      pages: Array.from({ length: count }, () => page),
      revision: 1,
    }) as unknown as SemanticLayout;

  function resting() {
    let current = layoutOf(40);
    const rest = createWriterRest(hostTimers(() => null));
    const made: string[] = [];
    const published: number[] = [];
    let time = 0;
    /** One page in each step, reported from the page that the host asks for. */
    function* pass(name: string): Generator<unknown, SemanticLayout, void> {
      made.push(name);
      for (let count = 1; count < 40; count += 1) {
        time += 20;
        const after = deferred.pageAfterView();
        yield after === undefined || count <= after
          ? undefined
          : {
              pages: layoutOf(count).pages,
              finalize: (pages: unknown[]) => layoutOf(pages.length),
              coversView: true,
            };
      }
      return layoutOf(40);
    }
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 2,
      current: () => current,
      revision: () => 1,
      rest,
      publish: (layout) => {
        current = layout;
        published.push(made.length);
      },
      snapshot: () => () => {
        throw new Error('the page tree goes on from any state');
      },
    });
    return { deferred, made, published, pass, rest };
  }
  const wait = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));

  test('wait until no key comes, and are laid out once', async () => {
    const { deferred, made, published, pass, rest } = resting();
    for (const name of ['first', 'second', 'third']) {
      rest.active();
      deferred.abandon();
      deferred.run(pass(name) as never, 1);
      expect(deferred.resting()).toBe(true);
      await wait(30);
    }
    expect(published).toEqual([]);
    await wait(600);
    expect(made).toEqual(['first', 'second', 'third']);
    expect(published).toHaveLength(1);
    expect(deferred.pending()).toBe(false);
  });

  test('are filled at once up to the page that the reader goes to', () => {
    const { deferred, published, pass } = resting();
    deferred.run(pass('first') as never, 1);
    deferred.show(2);
    expect(published).toEqual([]);
    deferred.show(3);
    expect(published).toHaveLength(1);
    expect(deferred.pending()).toBe(true);
    deferred.finish();
    expect(deferred.pending()).toBe(false);
    expect(published).toHaveLength(2);
  });
});

describe('a pass with only its answer left', () => {
  test('shows the finished body before processing more offscreen page numbers', () => {
    let time = 0;
    const page = {} as SemanticLayout['pages'][number];
    const previous = { pages: [page, page, page] } as SemanticLayout;
    const interim = { ...previous, revision: 1 };
    const complete = { ...interim, pages: [...interim.pages] };
    const published: SemanticLayout[] = [];
    const reported: number[] = [];
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => previous,
      revision: () => 1,
      publish: (layout) => void published.push(layout),
      passTimed: (ms) => void reported.push(ms),
      snapshot: () => () => {},
    });
    function* steps() {
      time += 4;
      yield { pages: interim.pages, finalize: () => interim, settled: true };
      time += 12;
      yield { pages: interim.pages, finalize: () => interim, settled: true };
      time += 8;
      return complete;
    }
    try {
      expect(deferred.run(steps(), 1)).toBe(interim);
      expect(time).toBe(16);
      expect(deferred.pending()).toBe(true);
      expect(reported).toEqual([]);
      deferred.finish();
      expect(deferred.pending()).toBe(false);
      expect(published).toEqual([complete]);
      expect(reported).toEqual([24]);
    } finally {
      deferred.cancel();
    }
  });

  test('a newer edit during paint preparation keeps the completed layout session', async () => {
    let time = 0;
    let restored = false;
    let published = false;
    const layout = { pages: Array.from({ length: 64 }, () => ({})) } as SemanticLayout;
    let complete!: () => void;
    const ready = new Promise<void>((resolve) => (complete = resolve));
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => layout,
      revision: () => 1,
      selection: () => {
        throw new Error('an abandoned pass must not read the caret');
      },
      publish: () => void (published = true),
      snapshot: () => () => void (restored = true),
    });
    function* steps() {
      time += 100;
      complete();
      return layout;
    }
    try {
      deferred.run(steps(), 1, true, layout);
      await ready;
      expect(deferred.pending()).toBe(true);
      deferred.abandon();
      expect(deferred.pending()).toBe(false);
      expect(restored).toBe(false);
      expect(published).toBe(false);
    } finally {
      deferred.cancel();
    }
  });

  test('shows every page it has, and a newer edit drops it without putting anything back', () => {
    const restore = setDeferredLayoutForTest(1, 40);
    let time = 0;
    const page = {} as SemanticLayout['pages'][number];
    const previous = { pages: Array.from({ length: 10 }, () => page) } as SemanticLayout;
    const interim = { pages: Array.from({ length: 10 }, () => page) } as SemanticLayout;
    const published: SemanticLayout[] = [];
    let restored = 0;
    const deferred = createDeferredLayout({
      now: () => time,
      pageAfterView: () => 1,
      current: () => previous,
      revision: () => 1,
      publish: (layout) => void published.push(layout),
      snapshot: () => () => void (restored += 1),
    });
    function* steps(): Generator<
      { pages: readonly unknown[]; finalize: () => SemanticLayout; settled: true },
      SemanticLayout,
      void
    > {
      time += 20;
      yield { pages: interim.pages, finalize: () => interim, settled: true };
      return { pages: [] } as unknown as SemanticLayout;
    }
    try {
      // As many pages as the previous layout: a settled pass defers all the same.
      expect(deferred.run(steps() as never, 1)).toBe(interim);
      expect(deferred.pending()).toBe(true);
      deferred.abandon();
      expect(restored).toBe(0);
      expect(published).toEqual([]);
      expect(deferred.pending()).toBe(false);
    } finally {
      deferred.cancel();
      restore();
    }
  });
});
