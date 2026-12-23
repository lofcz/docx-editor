import { afterEach, expect, test } from 'bun:test';
import {
  serializeOoxmlPart,
  withPart,
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPackage,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { createFixedMeasurer } from '../../layout/fixed-measurer.ts';
import { measuredParagraphTestRecorder } from '../../layout/paragraph-break-request.ts';
import type { SemanticLayout } from '../../layout/semantic-records.ts';
import { openPaperPages } from '../paper-pages.ts';
import { paperMarkupParts, type PaperMarkupPart } from '../paper-print.ts';
import { mountPaperView } from '../paper-view.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { updateSurfaceMeasurement } from '../surface-measurement.ts';
import { docx, mount, paragraph } from './paginated-surface-fixtures.ts';

const closing: (() => void)[] = [];
afterEach(() => {
  for (const close of closing.splice(0).reverse()) close();
});

function open(body: string) {
  const host = mount(body);
  const pages = openPaperPages(host.surface);
  closing.push(() => {
    pages.dispose();
    host.surface.destroy();
    host.container.remove();
  });
  return { ...host, pages };
}

const textOf = (layout: SemanticLayout): string[] =>
  layout.pages.map((page) =>
    page.fragments
      .flatMap((fragment) => (fragment.kind === 'paragraph' ? fragment.lines : []))
      .map((line) => line.spans.map((span) => span.text).join(''))
      .join('|')
  );

/** Every paragraph once more, in capitals: a projection that keeps no node of the text it changes. */
function capitals(pkg: OoxmlPackage): OoxmlPackage {
  const part = pkg.parts.get(pkg.mainDocumentPart)!;
  const xml = serializeOoxmlPart(part).replace(
    /(<w:t[^>]*>)([^<]*)/g,
    (_, tag, text) => tag + text.toUpperCase()
  );
  const read = readOoxmlPart(xml, { name: part.name, contentType: part.contentType });
  if (!read.ok) throw new Error(read.reason);
  return withPart(pkg, read.part);
}

const LONG = Array.from({ length: 140 }, (_, index) => paragraph(`Paragraph ${index}`)).join('');

test('a document without editor room has one layout for the screen and for paper', async () => {
  const { surface, pages } = open(LONG);
  expect(await pages.layout()).toBe(surface.layout());
  surface.type('New ');
  const next = await pages.layout();
  expect(next).toBe(surface.layout());
  expect(textOf(next)[0]).toStartWith('New Paragraph 0');
});

test('the appearance a host gives paragraphs is on paper too and needs no second layout', async () => {
  const container = document.createElement('div');
  const host = mountPaginatedSurface(container, docx(LONG), {
    scale: 1,
    paragraphAppearance: { id: 'plain', resolve: () => ({}) },
  });
  if (!host.ok) throw new Error(host.reason);
  const pages = openPaperPages(host.surface);
  closing.push(() => {
    pages.dispose();
    host.surface.destroy();
  });
  expect(await pages.layout()).toBe(host.surface.layout());
});

test('room for block controls stays off the paper', async () => {
  const plain = open(LONG);
  const expected = textOf(plain.surface.layout());
  const { surface, pages } = open(LONG);
  const ids = surface.session.paragraphIds();
  surface.setBlockReservations(new Map(ids.slice(0, 30).map((id) => [id, 60])));
  expect(surface.layout().pages.length).toBeGreaterThan(expected.length);
  expect(textOf(await pages.layout())).toEqual(expected);
  // A later edit lays out the changed page again and keeps the others.
  const before = await pages.layout();
  surface.setSelection({
    anchor: { paragraphId: ids.at(-1)!, offset: 0 },
    head: { paragraphId: ids.at(-1)!, offset: 0 },
  });
  surface.type('Last ');
  const after = await pages.layout();
  expect(textOf(after).at(-1)).toEndWith('Last Paragraph 139');
  expect(after.pages[0]).toBe(before.pages[0]!);
});

test('room that a host keeps on paper too parts the pages as on screen', async () => {
  const { surface } = open(LONG);
  const plain = surface.layout().pages.length;
  const ids = surface.session.paragraphIds();
  const room = (from: number) =>
    new Map(
      ids.slice(from, from + 30).map((id) => [id, { left: 0, right: 0, top: 10, bottom: 8 }])
    );
  let from = 0;
  const pages = openPaperPages(surface, { blockInsets: () => room(from) });
  closing.push(() => pages.dispose());
  surface.setBlockInsets(room(0));
  const paper = await pages.layout();
  expect(paper.pages.length).toBeGreaterThan(plain);
  expect(textOf(paper)).toEqual(textOf(surface.layout()));
  // The room follows the document.
  from = 40;
  surface.type('New ');
  surface.setBlockInsets(room(40));
  const next = textOf(await pages.layout());
  expect(next).toEqual(textOf(surface.layout()));
  expect(next).not.toEqual(textOf(paper));
  expect(next[0]).toStartWith('New Paragraph 0');
});

test('a projection prints, and the document keeps its own text', async () => {
  const { surface, pages } = open(paragraph('one') + paragraph('two'));
  pages.setProjection(capitals);
  expect(textOf(await pages.layout())).toEqual(['ONE|TWO']);
  expect(surface.session.bodyText()).toBe('one\ntwo');
  expect(pages.current()).not.toBeNull();
  surface.type('x');
  expect(pages.current()).toBeNull();
  expect(textOf(await pages.layout())).toEqual(['XONE|TWO']);
  pages.setProjection(null);
  expect(await pages.layout()).toBe(surface.layout());
});

test('a document that changes while its pages are laid out answers with the new pages', async () => {
  const { surface, pages } = open(LONG);
  pages.setProjection(capitals);
  const laidOut = pages.layout();
  surface.type('late ');
  expect(textOf(await laidOut)[0]).toStartWith('LATE PARAGRAPH 0');
});

test('the sheets hold every page without editing marks or inline styles', async () => {
  const { pages } = open(
    `<w:sdt><w:sdtPr><w:alias w:val="Name of the control"/><w:text/></w:sdtPr><w:sdtContent>${paragraph('Controlled')}</w:sdtContent></w:sdt>${LONG}`
  );
  const layout = await pages.layout();
  const frame = document.createElement('iframe');
  document.body.append(frame);
  closing.push(() => frame.remove());
  const target = frame.contentDocument!;
  const sheets = await pages.sheetsIn(target);
  expect(sheets.pages).toHaveLength(layout.pages.length);
  expect(sheets.pages.map((page) => page.textContent).join('')).toContain('Paragraph 139');
  // The names, outlines and widgets of content controls are for the editor.
  expect(target.body.textContent).toContain('Controlled');
  expect(target.body.textContent).not.toContain('Name of the control');
  expect(target.querySelectorAll('button, .docx-content-control-chrome, .docx-hf')).toHaveLength(0);
  expect(
    target.querySelectorAll('[style], [contenteditable], [data-paragraph-id], [data-start]')
  ).toHaveLength(0);
  const css = sheets.style.textContent!;
  const { width, height } = layout.pages[0]!.box;
  expect(css).toContain(`@page docx-sheet-1 { size: ${width}pt ${height}pt; margin: 0; }`);
  sheets.dispose();
  expect(target.body.childElementCount).toBe(0);
  expect(target.querySelectorAll('style')).toHaveLength(0);
});

test('a long document leaves in parts that hold every page once', async () => {
  const { surface, pages } = open(LONG);
  const total = (await pages.layout()).pages.length;
  expect(total).toBeGreaterThan(2);
  const words = (html: string) => [...html.matchAll(/Paragraph \d+/g)].map(([word]) => word);
  const reference = (id: string) => `https://files.invalid/${id}`;
  const all = await Array.fromAsync(paperMarkupParts(pages, reference, { pagesPerPart: total }));
  expect(all).toHaveLength(1);
  const parts: PaperMarkupPart[] = [];
  for await (const part of paperMarkupParts(pages, reference, { pagesPerPart: 2 })) {
    // The sheets of a part are gone before the next one is built.
    expect(document.querySelectorAll('iframe')).toHaveLength(0);
    parts.push(part);
  }
  expect(parts.map(({ from, count, pages }) => [from, count, pages])).toEqual(
    Array.from({ length: Math.ceil(total / 2) }, (_, index) => [
      index * 2,
      Math.min(2, total - index * 2),
      total,
    ])
  );
  expect(parts.flatMap(({ html }) => words(html))).toEqual(words(all[0]!.html));

  // One state of the document in all parts, or none.
  const changed = async () => {
    for await (const _part of paperMarkupParts(pages, reference, { pagesPerPart: 2 }))
      surface.type('x');
  };
  expect(changed()).rejects.toThrow('The document changed while it was printed.');
});

test('the print view follows the document and leaves it alone', async () => {
  const { surface, pages } = open(LONG);
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  document.body.append(scroller);
  const counts: number[] = [];
  const view = mountPaperView(surface, pages, scroller, {
    scale: 96 / 72,
    onPages: ({ pages }) => counts.push(pages),
  });
  closing.push(() => {
    view.destroy();
    scroller.remove();
  });
  await view.ready;
  const shown = () => scroller.querySelectorAll('.docx-page').length;
  expect(shown()).toBe(surface.layout().pages.length);
  expect(scroller.querySelector('[contenteditable="true"]')).toBeNull();
  const before = counts.at(-1)!;
  surface.selectAll();
  surface.type('Short');
  await pages.layout();
  await Promise.resolve();
  expect(counts.at(-1)).toBeLessThan(before);
  expect(shown()).toBe(1);
  view.destroy();
  expect(scroller.childElementCount).toBe(0);
});

test('paper takes the line breaks of the screen for every paragraph that it does not change', async () => {
  const words = (index: number) =>
    `Paragraph ${index} ${'has more words than one line '.repeat(9)}`;
  const { surface, pages } = open(
    Array.from({ length: 40 }, (_, index) => paragraph(words(index))).join('')
  );
  surface.layout();
  // One paragraph more at the top: another package, and the rest of it is the same nodes.
  pages.setProjection((pkg) => {
    const part = pkg.parts.get(pkg.mainDocumentPart)!;
    const added = readOoxmlPart(
      serializeOoxmlPart(part).replace(/(<w:body>)/, `$1${paragraph('Only on paper')}`),
      { name: part.name, contentType: part.contentType }
    );
    if (!added.ok) throw new Error(added.reason);
    const [body, from] = [part.root.children, added.part.root.children].map((children) =>
      children.find((node) => node.kind === 'body')!
    ) as [OoxmlElement, OoxmlElement];
    const first = { ...from.children[0]!, id: 'only-on-paper' } as OoxmlElement;
    const root = {
      ...part.root,
      children: part.root.children.map((node) =>
        node === body ? { ...body, children: [first, ...body.children] } : node
      ),
    } as OoxmlElement;
    return withPart(pkg, { ...part, root });
  });
  const measured = measuredParagraphTestRecorder();
  const paper = await pages.layout();
  measured.dispose();
  expect(textOf(paper)[0]).toStartWith('Only on paper|Paragraph 0');
  expect(measured.paragraphIds).toEqual(['only-on-paper']);
});

test('fonts that come under new names repaint the paper and keep its lines', async () => {
  const container = document.createElement('div');
  const measurer = createFixedMeasurer();
  const named = (alias: string) => ({
    measurer,
    producer: 'same widths',
    fontAlias: () => alias,
    defaultFontFamily: 'Inter',
  });
  const host = mountPaginatedSurface(container, docx(LONG), { scale: 1, ...named('first') });
  if (!host.ok) throw new Error(host.reason);
  const pages = openPaperPages(host.surface);
  closing.push(() => {
    pages.dispose();
    host.surface.destroy();
  });
  pages.setProjection(capitals);
  const before = await pages.settled(true);
  let told = 0;
  pages.subscribe(() => (told += 1));
  updateSurfaceMeasurement(host.surface, named('second'));
  expect(told).toBe(1);
  const after = await pages.settled(true);
  expect(after.layout).toBe(before.layout);
  expect(before.paint.fontAlias?.('Inter')).toBe('first');
  expect(after.paint.fontAlias?.('Inter')).toBe('second');
});

const BOOK = Array.from({ length: 1600 }, (_, index) => paragraph(`Paragraph ${index}`)).join('');

test('a reader sees their place in a long document before its last pages stand', async () => {
  const { pages } = open(BOOK);
  pages.setProjection(capitals);
  const seen: string[][] = [];
  const whole = await pages.settled(true, {
    holds: (layout) => textOf(layout).some((text) => text.includes('PARAGRAPH 700')),
    show: ({ layout }) => void seen.push(textOf(layout)),
  });
  const all = textOf(whole.layout);
  expect(seen).toHaveLength(1);
  expect(seen[0]!.length).toBeLessThan(all.length);
  expect(seen[0]!.join()).toContain('PARAGRAPH 700|');
  // What is shown early is final.
  expect(all.slice(0, seen[0]!.length)).toEqual(seen[0]!);
  expect(all.join('|').match(/PARAGRAPH/g)).toHaveLength(1600);
});

test('a place that is not on paper waits for all pages', async () => {
  const { pages } = open(BOOK);
  pages.setProjection(capitals);
  let shown = 0;
  await pages.settled(true, { holds: () => false, show: () => (shown += 1) });
  expect(shown).toBe(0);
});

test('the print view of a long document names the number of pages once it is known', async () => {
  const { surface, pages } = open(BOOK);
  pages.setProjection(capitals);
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  document.body.append(scroller);
  const counts: (number | null)[] = [];
  const view = mountPaperView(surface, pages, scroller, {
    scale: 1,
    onPages: ({ pages: count }) => void counts.push(count),
  });
  await view.ready;
  expect(counts).toEqual([null]);
  expect(scroller.querySelector('.docx-page')!.textContent).toContain('PARAGRAPH 0');
  const { layout } = await pages.settled(true);
  await Promise.resolve();
  expect(counts).toEqual([null, layout.pages.length]);
  view.destroy();
  scroller.remove();
});

test('pages that are prepared in idle time leave a writer alone, and a reader ends the wait', async () => {
  const { surface, pages } = open(BOOK);
  let projected = 0;
  let last = 0;
  pages.setProjection((pkg) => {
    projected += 1;
    last = performance.now();
    return capitals(pkg);
  });
  const ahead = pages.layout();
  const moment = () => new Promise((resolve) => setTimeout(resolve, 60));
  await moment();
  for (let key = 0; key < 6; key += 1) {
    surface.type('x');
    await moment();
  }
  // No key made the paper look at the document again.
  expect(projected).toBe(1);
  const asked = performance.now();
  const layout = await pages.layout({ urgent: true });
  expect(projected).toBe(2);
  expect(last - asked).toBeLessThan(500);
  expect(textOf(layout)[0]).toStartWith('XXXXXXPARAGRAPH 0|');
  expect(await ahead).toBe(layout);
});

test('a document that rests after an edit is prepared without anybody asking', async () => {
  const { surface, pages } = open(
    Array.from({ length: 200 }, (_, index) => paragraph(`Paragraph ${index}`)).join('')
  );
  pages.setProjection(capitals);
  const ahead = pages.layout();
  // Before the first slice has ended: the paper works on a version that is not the last.
  surface.type('Later ');
  expect(textOf(await ahead)[0]).toStartWith('LATER PARAGRAPH 0|');
});
/** A scroller with a height, which the test DOM does not lay out. */
function scrollerOf(content?: HTMLElement): HTMLElement {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperty(scroller, 'clientHeight', { value: 300 });
  Object.defineProperty(scroller, 'scrollHeight', { value: 100_000 });
  document.body.append(scroller);
  if (content) scroller.append(content);
  closing.push(() => scroller.remove());
  return scroller;
}

test('a reader who only looked at the paper is back at the same line in the editor', async () => {
  const { surface, pages, container } = open(LONG);
  // Paper has none of the lines that the reader sees in the editor.
  const text = (node: OoxmlNode): string =>
    node.kind === 'textValue' ? node.value : node.children.map(text).join('');
  pages.setProjection((pkg) => {
    const part = pkg.parts.get(pkg.mainDocumentPart)!;
    const root = part.root as OoxmlElement;
    const children = root.children.map((node) =>
      node.kind === 'body'
        ? {
            ...node,
            children: node.children.filter(
              (one) => !/^Paragraph 6[5-9]$|^Paragraph 7\d$/.test(text(one))
            ),
          }
        : node
    );
    return withPart(pkg, { ...part, root: { ...root, children } } as OoxmlPart);
  });
  const editor = scrollerOf(container);
  const { paintScale } = surface.overlayCoordinates();
  const layout = surface.layout();
  const page = layout.pages.find(({ fragments }) =>
    fragments.some(
      (one) => one.kind === 'paragraph' && one.lines[0]?.spans[0]?.text === 'Paragraph 65'
    )
  )!;
  const line = page.fragments.find(
    (one) => one.kind === 'paragraph' && one.lines[0]?.spans[0]?.text === 'Paragraph 65'
  )!;
  const start = Math.round((page.box.y + line.box.y) * paintScale) + 3;
  editor.scrollTop = start;
  const paper = scrollerOf();
  const view = mountPaperView(surface, pages, paper, { scale: 1 });
  closing.push(() => view.destroy());
  await view.ready;
  // It opens at the nearest line that paper has.
  expect(paper.scrollTop).toBeGreaterThan(1000);
  view.setScale(1.5);
  view.returnToEditor();
  expect(editor.scrollTop).toBe(start);
  // A reader who scrolls on paper takes the new place along.
  paper.scrollTop = 40;
  view.returnToEditor();
  expect(editor.scrollTop).toBeLessThan(start);
});

test('the mark of a tracked paragraph stays off the paper', async () => {
  const { container, pages } = open(
    '<w:p><w:pPr><w:rPr><w:ins w:id="1" w:author="A"/></w:rPr></w:pPr><w:ins w:id="2" w:author="A"><w:r><w:t>New</w:t></w:r></w:ins></w:p>' +
      paragraph('Old')
  );
  // The review tools of the editor read it, and the editor stylesheet hides it.
  expect(container.querySelectorAll('.docx-revision-pmark')).toHaveLength(1);
  const frame = document.createElement('iframe');
  document.body.append(frame);
  closing.push(() => frame.remove());
  const sheets = await pages.sheetsIn(frame.contentDocument!);
  expect(sheets.pages[0]!.textContent).toContain('New');
  expect(sheets.pages[0]!.textContent).not.toContain('\u00b6');
  sheets.dispose();
});
