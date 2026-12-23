// A key in plain text writes the changed runs of its paragraph, and the offsets after them.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../../editor/paginated-surface.ts';
import type { SemanticLayout } from '../../layout/semantic-records.ts';
import { docx } from '../../editor/__tests__/paginated-surface-fixtures.ts';
import type { PreserveParagraphRoots } from '../semantic-paint-paragraph-roots.ts';
import { paintSemanticLayout, paintSemanticLayoutWithAuthorSlots } from '../semantic-paint.ts';

const run = (text: string, bold = false) =>
  `<w:r>${bold ? '<w:rPr><w:b/></w:rPr>' : ''}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const plain = 'Žluťoučký kůň úpěl ďábelské ódy a neslyšel ozvěnu. '.repeat(5);
const body =
  `<w:p>${run(plain)}</w:p>` +
  `<w:p>${run('Zadání: ', true)}${run(plain)}${run('konec', true)}${run(' – „uvozovky“.')}</w:p>` +
  `<w:p><w:pPr><w:jc w:val="both"/></w:pPr>${run(plain)}</w:p>` +
  '<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr/><w:p>${run('Buňka vedle')}</w:p></w:tc>` +
  `<w:tc><w:tcPr/><w:p>${run('Krátký text buňky')}</w:p></w:tc></w:tr></w:tbl><w:p/>`;

function layouts(paragraph: number, offset: number): [SemanticLayout, SemanticLayout] {
  const mounted = mountPaginatedSurface(document.createElement('div'), docx(body), {
    scale: 1,
  });
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const paragraphId = surface.session.paragraphIds()[paragraph]!;
  const at = { paragraphId, offset };
  surface.setSelection({ anchor: at, head: at });
  const before = surface.layout();
  surface.type('i');
  const after = surface.layout();
  surface.destroy();
  return [before, after];
}

const lines = (host: HTMLElement) => [...host.querySelectorAll<HTMLElement>('.docx-line')];

for (const [name, paragraph, kept] of [
  ['one style', 0, true],
  ['several styles', 1, true],
  ['justified text', 2, false],
] as const)
  test(`a key in a paragraph with ${name} paints as from nothing`, () => {
    const [before, after] = layouts(paragraph, 12);
    const host = document.createElement('div');
    paintSemanticLayout(host, before, { scale: 1 });
    const old = lines(host);
    const runs = old.map((line) => [...line.children]);
    paintSemanticLayout(host, after, { scale: 1 });
    const fresh = document.createElement('div');
    paintSemanticLayout(fresh, after, { scale: 1 });
    expect(host.innerHTML).toBe(fresh.innerHTML);
    expect(lines(host)).toEqual(old);
    if (kept) expect(lines(host).map((line) => [...line.children])).toEqual(runs);
  });

for (const [name, paragraph] of [
  ['the body', 0],
  ['a cell', 4],
] as const)
  test(`a key in ${name} calls no host that borrowed elements`, () => {
    const [before, after] = layouts(paragraph, 5);
    const host = document.createElement('div');
    let calls = 0;
    const paint = (layout: SemanticLayout, keepsText: boolean) =>
      paintSemanticLayoutWithAuthorSlots(
        host,
        layout,
        { scale: 1 },
        undefined,
        'attribute',
        Object.assign(() => void (calls += 1), { keepsText })
      );
    paint(before, true);
    expect(calls).toBe(1);
    expect(paint(after, true)?.size).toBe(1);
    expect(calls).toBe(1);
    const text = host.innerHTML;
    // The next paint compares with what this one wrote.
    paint(before, false);
    expect(calls).toBe(2);
    expect(paint(after, false)).toBe(null);
    expect(host.innerHTML).toBe(text);
  });

test('the first letter of an empty paragraph, and its removal, repaint only the paragraph', () => {
  const [empty, letter] = layouts(5, 0);
  const paint = (host: HTMLElement, layout: SemanticLayout, asked = () => {}) =>
    paintSemanticLayoutWithAuthorSlots(
      host,
      layout,
      { scale: 1 },
      undefined,
      'attribute',
      Object.assign(asked, { keepsText: true })
    );
  const fresh = (layout: SemanticLayout) => {
    const host = document.createElement('div');
    paint(host, layout);
    return host.innerHTML;
  };
  const host = document.createElement('div');
  let calls = 0;
  const count = () => void (calls += 1);
  paint(host, empty, count);
  const line = lines(host).at(-1)!;
  for (const layout of [letter, empty, letter]) {
    expect(paint(host, layout, count)?.size).toBe(1);
    expect(host.innerHTML).toBe(fresh(layout));
    expect(lines(host).at(-1)).toBe(line);
  }
  expect(calls).toBe(1);
});

test('a host keeps the blocks of a page when a paragraph is split after a key', () => {
  const mounted = mountPaginatedSurface(document.createElement('div'), docx(body), { scale: 1 });
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const at = { paragraphId: surface.session.paragraphIds()[1]!, offset: 12 };
  surface.setSelection({ anchor: at, head: at });
  const steps = [surface.layout()];
  surface.type('i');
  steps.push(surface.layout());
  surface.splitParagraph();
  steps.push(surface.layout());
  surface.destroy();
  const host = document.createElement('div');
  const kept: boolean[] = [];
  const beforePaint = Object.assign(
    (_: ReadonlySet<number>, preserve: PreserveParagraphRoots) =>
      void kept.push(
        preserve(
          0,
          () => true,
          (root) => root
        )
      ),
    { keepsText: true }
  );
  const written = steps.map((layout) =>
    paintSemanticLayoutWithAuthorSlots(
      host,
      layout,
      { scale: 1 },
      undefined,
      'attribute',
      beforePaint
    )
  );
  expect(written.map((paragraphs) => paragraphs?.size)).toEqual([undefined, 1, undefined]);
  // The first paint has nothing to keep, and the key calls no host.
  expect(kept).toEqual([false, true]);
  const fresh = document.createElement('div');
  paintSemanticLayout(fresh, steps[2]!, { scale: 1 });
  expect(host.innerHTML).toBe(fresh.innerHTML);
});

/** The caret of `node` after "replace data" (DOM Standard, steps 8 to 11), which happy-dom leaves out. */
function movesCaretAsBrowsersDo(native: Selection): () => void {
  const { insertData, deleteData, replaceData } = Text.prototype;
  const replace = (node: Text, offset: number, count: number, data: string) => {
    const [at, inside] = [native.anchorOffset, native.anchorNode === node];
    replaceData.call(node, offset, count, data);
    if (!inside) return;
    const moved = at <= offset ? at : at <= offset + count ? offset : at + data.length - count;
    native.collapse(node, moved);
  };
  Text.prototype.replaceData = function (this: Text, offset, count, data) {
    replace(this, offset, count, data);
  };
  Text.prototype.insertData = function (this: Text, offset, data) {
    replace(this, offset, 0, data);
  };
  Text.prototype.deleteData = function (this: Text, offset, count) {
    replace(this, offset, count, '');
  };
  return () => void Object.assign(Text.prototype, { insertData, deleteData, replaceData });
}

test('the caret of the browser follows typed text without a selection write', () => {
  const container = document.createElement('div');
  document.body.append(container);
  const mounted = mountPaginatedSurface(container, docx(body), { scale: 1 });
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const native = document.getSelection()!;
  const write = native.setBaseAndExtent.bind(native);
  const restoreText = movesCaretAsBrowsersDo(native);
  let writes = 0;
  native.setBaseAndExtent = (...ends) => {
    writes += 1;
    write(...ends);
  };
  try {
    const at = { paragraphId: surface.session.paragraphIds()[1]!, offset: 12 };
    surface.setSelection({ anchor: at, head: at });
    writes = 0;
    for (const letter of ['q', 'x', 'q']) {
      const before = (native.anchorNode as Text).data.slice(0, native.anchorOffset);
      surface.type(letter);
      surface.flushPendingInput();
      expect((native.anchorNode as Text).data.slice(0, native.anchorOffset)).toBe(before + letter);
    }
    expect(writes).toBe(0);
  } finally {
    native.setBaseAndExtent = write;
    restoreText();
    surface.destroy();
    container.remove();
  }
});

test('a word at the end of a paragraph or a cell keeps every element but the runs', () => {
  // Body text, bold text, and the plain, dark and centered cells of a table.
  const cell = (props: string, paragraph: string) =>
    `<w:tc><w:tcPr>${props}</w:tcPr><w:p>${paragraph}</w:p></w:tc>`;
  const story =
    `<w:p>${run('Slovo')}</w:p><w:p>${run('Tučně', true)}</w:p>` +
    '<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid><w:tr>' +
    cell('', run('Buňka')) +
    cell('<w:shd w:val="clear" w:color="auto" w:fill="1F2937"/>', run('Tmavá')) +
    cell('', `<w:pPr><w:jc w:val="center"/></w:pPr>${run('Střed')}`) +
    '</w:tr></w:tbl><w:p/>';
  for (const paragraph of [0, 1, 2, 3, 4]) {
    const mounted = mountPaginatedSurface(document.createElement('div'), docx(story), { scale: 1 });
    if (!mounted.ok) throw new Error(mounted.reason);
    const { surface } = mounted;
    const at = { paragraphId: surface.session.paragraphIds()[paragraph]!, offset: 5 };
    surface.setSelection({ anchor: at, head: at });
    const host = document.createElement('div');
    const paint = () =>
      paintSemanticLayoutWithAuthorSlots(
        host,
        surface.layout(),
        { scale: 1 },
        undefined,
        'attribute',
        Object.assign(() => {}, { keepsText: true })
      );
    paint();
    const kept = [...host.querySelectorAll('.docx-paragraph-fragment, .docx-table-cell')];
    for (const letter of [' ', 'n', ' ', ' ', '„', 'x']) {
      surface.type(letter);
      expect([...(paint() ?? [])], `paragraph ${paragraph}, "${letter}"`).toEqual([at.paragraphId]);
      const fresh = document.createElement('div');
      paintSemanticLayout(fresh, surface.layout(), { scale: 1 });
      expect(host.innerHTML).toBe(fresh.innerHTML);
    }
    expect([...host.querySelectorAll('.docx-paragraph-fragment, .docx-table-cell')]).toEqual(kept);
    surface.destroy();
  }
});
