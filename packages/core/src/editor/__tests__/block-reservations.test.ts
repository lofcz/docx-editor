import { expect, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { docx, p } from '../../automation/__tests__/support/protocol.ts';
import {
  createBlockReservationState,
  quantizeBlockReservation,
} from '../../layout/block-reservations.ts';
import { caretAt } from '../../layout/semantic-interaction.ts';
import { pagesOf } from '../../layout/flow/view/pages-of-layout.ts';
import { paragraphTextOf } from '../../store/store/tree-op-apply.ts';

const contextual = (text: string) =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="400"/><w:contextualSpacing/></w:pPr>` +
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

function open(document: Uint8Array) {
  const container = globalThis.document.createElement('div');
  globalThis.document.body.append(container);
  const editor = createDocxEditor({ container, document });
  const surface = editor.surface!;
  const idOf = (text: string) =>
    surface.session
      .paragraphIds()
      .find((id) => paragraphTextOf(surface.session.part(), id) === text)!;
  const caretOf = (text: string) => {
    surface.flushPendingInput();
    return caretAt(surface.layout(), { paragraphId: idOf(text), offset: 0 })!;
  };
  let frames = 0;
  const stop = surface.observePaint({ afterPaint: () => (frames += 1) });
  return {
    editor,
    surface,
    idOf,
    caretOf,
    yOf: (text: string) => caretOf(text).y,
    frames: () => frames,
    close: () => {
      stop();
      editor.destroy();
      container.remove();
    },
  };
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 20));
const bytesOf = async (doc: ReturnType<typeof open>) => new Uint8Array(await doc.editor.save());

test('a reservation moves only the following content, by exactly its points', async () => {
  const doc = open(docx(p('Alpha') + p('Beta') + p('Gamma')));
  try {
    const before = [doc.yOf('Alpha'), doc.yOf('Beta'), doc.yOf('Gamma')];
    const revision = doc.surface.session.packageRevision();
    doc.surface.setBlockReservations(new Map([[doc.idOf('Alpha'), 30]]));
    await settle();
    expect([doc.yOf('Alpha'), doc.yOf('Beta'), doc.yOf('Gamma')]).toEqual([
      before[0]!,
      before[1]! + 30,
      before[2]! + 30,
    ]);
    // Painted, not merely laid out.
    const painted = doc.surface
      .hostElement()
      .querySelector<HTMLElement>(`[data-paragraph-id="${doc.idOf('Beta')}"]`);
    expect(painted).not.toBeNull();
    // A view input: no revision, no history entry.
    expect(doc.surface.session.packageRevision()).toBe(revision);
    expect(doc.surface.state().canUndo).toBe(false);
    doc.surface.setBlockReservations(new Map([[doc.idOf('Beta'), 12]]));
    await settle();
    expect([doc.yOf('Beta'), doc.yOf('Gamma')]).toEqual([before[1]!, before[2]! + 12]);
    doc.surface.setBlockReservations(new Map());
    await settle();
    expect([doc.yOf('Alpha'), doc.yOf('Beta'), doc.yOf('Gamma')]).toEqual(before);
    expect(doc.surface.state().canUndo).toBe(false);
  } finally {
    doc.close();
  }
});

test('a reservation in a table cell makes its row higher, and gives the height back', async () => {
  const cell = (text: string) =>
    `<w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${p(text)}</w:tc>`;
  const row = (left: string, right: string) => `<w:tr>${cell(left)}${cell(right)}</w:tr>`;
  const table =
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
    `${row('Drawn', 'Beside')}${row('Below', 'Last')}</w:tbl>`;
  const doc = open(docx(table + p('After')));
  const places = () => ['Drawn', 'Beside', 'Below', 'After'].map((text) => doc.yOf(text));
  try {
    const before = places();
    doc.surface.setBlockReservations(new Map([[doc.idOf('Drawn'), 100]]));
    await settle();
    expect(places()).toEqual([before[0]!, before[1]!, before[2]! + 100, before[3]! + 100]);
    const painted = doc.surface
      .hostElement()
      .querySelector<HTMLElement>(`[data-paragraph-id="${doc.idOf('Below')}"]`);
    expect(painted).not.toBeNull();
    // Typing beside the widget keeps its room.
    doc.surface.setSelection({
      anchor: { paragraphId: doc.idOf('Beside'), offset: 6 },
      head: { paragraphId: doc.idOf('Beside'), offset: 6 },
    });
    doc.surface.type('s');
    expect(doc.yOf('After')).toBe(before[3]! + 100);
    doc.surface.setBlockReservations(new Map());
    await settle();
    expect([doc.yOf('Below'), doc.yOf('After')]).toEqual([before[2]!, before[3]!]);
  } finally {
    doc.close();
  }
});

test('a widget as high as its text keeps the lines together in a cell, and changes no text', async () => {
  const five = p('One').replace('</w:r>', '<w:br/><w:t>a</w:t>'.repeat(4) + '</w:r>');
  const table =
    '<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="6000"/></w:tblGrid><w:tr><w:tc><w:tcPr>' +
    `<w:tcW w:w="6000" w:type="dxa"/></w:tcPr>${five}</w:tc></w:tr></w:tbl>`;
  const rowsOn = (doc: ReturnType<typeof open>) =>
    doc.surface
      .layout()
      .pages.map(
        (page) =>
          page.fragments.flatMap((block) => (block.kind === 'table' ? block.rows : [])).length
      );
  // The table opens at the end of the first page and goes on over the page break.
  let above = 20;
  let doc = open(docx(p('Text').repeat(above) + table + p('After')));
  while (rowsOn(doc)[1] !== 1 && above < 90) {
    doc.close();
    doc = open(docx(p('Text').repeat((above += 1)) + table + p('After')));
  }
  try {
    expect(rowsOn(doc)).toEqual([1, 1]);
    const cell = doc.surface.session
      .paragraphIds()
      .find((id) => paragraphTextOf(doc.surface.session.part(), id).startsWith('One'))!;
    const frames = doc.frames();
    doc.surface.setBlockReservations(new Map([[doc.idOf('After'), 0]]));
    await settle();
    expect(doc.frames()).toBe(frames);
    doc.surface.setBlockReservations(
      new Map([
        [doc.idOf('After'), 0],
        [cell, 0],
      ])
    );
    await settle();
    expect(rowsOn(doc)).toEqual([0, 1]);
  } finally {
    doc.close();
  }
});

test('contextual spacing never absorbs a reservation', async () => {
  const doc = open(docx(contextual('One') + contextual('Two') + contextual('Three')));
  try {
    const gap = doc.yOf('Two') - doc.yOf('One');
    doc.surface.setBlockReservations(new Map([[doc.idOf('One'), 18]]));
    await settle();
    // Contextual spacing still drops the authored 20 pt gap; only the reservation remains.
    expect(gap).toBeLessThan(20);
    expect(doc.yOf('Two') - doc.yOf('One')).toBeCloseTo(gap + 18, 6);
    expect(doc.yOf('Three') - doc.yOf('Two')).toBeCloseTo(gap, 6);
  } finally {
    doc.close();
  }
});

test('reserved content height preserves the collapsed Word gap between paragraphs', async () => {
  const first = '<w:p><w:pPr><w:spacing w:after="80"/></w:pPr><w:r><w:t>Widget</w:t></w:r></w:p>';
  const next = '<w:p><w:pPr><w:spacing w:before="400"/></w:pPr><w:r><w:t>Next</w:t></w:r></w:p>';
  const doc = open(docx(first + next));
  try {
    const firstY = doc.yOf('Widget');
    const nextY = doc.yOf('Next');
    doc.surface.setBlockReservations(new Map([[doc.idOf('Widget'), 24]]));
    await settle();
    expect(doc.yOf('Widget')).toBe(firstY);
    expect(doc.yOf('Next') - nextY).toBe(24);
  } finally {
    doc.close();
  }
});

test('equal or noisy measurements never relayout, and values round up to a quarter point', async () => {
  expect(quantizeBlockReservation(10.1)).toBe(10.25);
  expect(quantizeBlockReservation(10.25)).toBe(10.25);
  expect(quantizeBlockReservation(10.2500001)).toBe(10.25);
  for (const invalid of [0, -4, Number.NaN, Number.POSITIVE_INFINITY])
    expect(quantizeBlockReservation(invalid)).toBe(0);
  expect(quantizeBlockReservation(1e9)).toBe(4 * 1584);
  const state = createBlockReservationState();
  expect(state.set(new Map([['a', 10.1]]))).toBe(true);
  const epoch = state.option()!.epoch;
  expect(state.set(new Map([['a', 10.2]]))).toBe(false);
  expect(state.option()!.epoch).toBe(epoch);
  expect(state.set(new Map([['a', -1]]))).toBe(true);
  expect(state.option()).toBeUndefined();
  expect(state.set(new Map())).toBe(false);

  const doc = open(docx(p('Alpha') + p('Beta')));
  try {
    const base = doc.yOf('Beta');
    doc.surface.setBlockReservations(new Map([[doc.idOf('Alpha'), 20.1]]));
    await settle();
    expect(doc.yOf('Beta')).toBe(base + 20.25);
    const frames = doc.frames();
    doc.surface.setBlockReservations(new Map([[doc.idOf('Alpha'), 20.2]]));
    doc.surface.setBlockReservations(new Map([[doc.idOf('Alpha'), 20.25]]));
    await settle();
    expect(doc.frames()).toBe(frames);
    expect(doc.yOf('Beta')).toBe(base + 20.25);
    // A reservation for an unknown paragraph is inert.
    doc.surface.setBlockReservations(new Map([['missing-paragraph', 40]]));
    await settle();
    expect(doc.yOf('Beta')).toBe(base);
  } finally {
    doc.close();
  }
});

test('a reservation larger than the rest of the page carries the following text to the next page', async () => {
  const lines = Array.from({ length: 8 }, (_, index) => p(`Line ${index + 1}`)).join('');
  const doc = open(docx(lines + p('Next')));
  try {
    expect(doc.caretOf('Next').pageIndex).toBe(0);
    doc.surface.setBlockReservations(new Map([[doc.idOf('Line 8'), 900]]));
    await settle();
    const next = doc.caretOf('Next');
    expect(next.pageIndex).toBe(1);
    // It opens the next page at its top line, with no blank page in between.
    expect(next.y).toBe(doc.caretOf('Line 1').y);
    expect(doc.surface.layout().pages).toHaveLength(2);
  } finally {
    doc.close();
  }
});

test('a widget paragraph that fits an empty page with its reservation moves there whole', async () => {
  const lines = Array.from({ length: 22 }, (_, index) => p(`Line ${index + 1}`)).join('');
  const doc = open(docx(lines + p('Widget') + p('Next')));
  try {
    const widget = doc.caretOf('Widget');
    expect(widget.pageIndex).toBe(0);
    const pageHeight = doc.surface.layout().pages[0]!.contentBox.height;
    // Taller than the rest of the first page, smaller than an empty one.
    const reserve = pageHeight - widget.y - 20;
    expect(reserve).toBeLessThan(pageHeight - 40);
    doc.surface.setBlockReservations(new Map([[doc.idOf('Widget'), reserve + 40]]));
    await settle();
    // The paragraph and its room open the next page, so the widget never clips.
    const moved = doc.caretOf('Widget');
    expect(moved.pageIndex).toBe(1);
    expect(moved.y).toBe(doc.caretOf('Line 1').y);
    const next = doc.caretOf('Next');
    expect(next.pageIndex).toBe(1);
    expect(next.y - moved.y).toBeGreaterThanOrEqual(reserve + 40);
    // The page before keeps its text; nothing else moves.
    expect(doc.caretOf('Line 22').pageIndex).toBe(0);
    doc.surface.setBlockReservations(new Map());
    await settle();
    expect(doc.caretOf('Widget').pageIndex).toBe(0);
  } finally {
    doc.close();
  }
});

test('the paragraphs one widget covers stay on one page with its room', async () => {
  const lines = Array.from({ length: 18 }, (_, index) => p(`Line ${index + 1}`)).join('');
  const heading = '<w:p><w:pPr><w:keepNext/></w:pPr><w:r><w:t>Heading</w:t></w:r></w:p>';
  const doc = open(docx(lines + heading + p('First') + p('Second') + p('Third') + p('Next')));
  try {
    const group = ['First', 'Second', 'Third'].map(doc.idOf);
    const third = doc.caretOf('Third');
    expect(third.pageIndex).toBe(0);
    const pageHeight = doc.surface.layout().pages[0]!.contentBox.height;
    const reserve = pageHeight - third.y - 10;
    // Without the group only the paragraph that carries the room moves on.
    doc.surface.setBlockReservations(new Map([[group[2]!, reserve + 40]]));
    await settle();
    expect(['First', 'Third'].map((text) => doc.caretOf(text).pageIndex)).toEqual([0, 1]);

    doc.surface.setBlockReservations(new Map([[group[2]!, reserve + 40]]), [group]);
    await settle();
    // The heading before the widget keeps with it.
    expect(
      ['Line 18', 'Heading', 'First', 'Second', 'Third', 'Next'].map(
        (text) => doc.caretOf(text).pageIndex
      )
    ).toEqual([0, 1, 1, 1, 1, 1]);
    expect(doc.surface.state().canUndo).toBe(false);

    // A widget no page can hold splits instead of moving on for ever.
    doc.surface.setBlockReservations(new Map([[group[2]!, pageHeight + 40]]), [group]);
    await settle();
    expect(doc.caretOf('First').pageIndex).toBeLessThanOrEqual(1);
    expect(doc.surface.layout().pages.length).toBeLessThanOrEqual(4);

    doc.surface.setBlockReservations(new Map());
    await settle();
    expect(['First', 'Third'].map((text) => doc.caretOf(text).pageIndex)).toEqual([0, 0]);
  } finally {
    doc.close();
  }
});

test('user history and saved files never see a reservation', async () => {
  const doc = open(docx(p('Alpha') + p('Beta') + p('Gamma')));
  try {
    const plain = await bytesOf(doc);
    const base = [doc.yOf('Beta'), doc.yOf('Gamma')];
    doc.surface.setBlockReservations(new Map([[doc.idOf('Alpha'), 24]]));
    await settle();
    expect(await bytesOf(doc)).toEqual(plain);

    const beta = doc.idOf('Beta');
    doc.surface.setSelection({
      anchor: { paragraphId: beta, offset: 4 },
      head: { paragraphId: beta, offset: 4 },
    });
    doc.surface.insertPlainText('!');
    doc.surface.flushPendingInput();
    expect(doc.yOf('Beta!')).toBe(base[0]! + 24);
    // One user edit, one undo step; the reservation stays in place throughout.
    expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(doc.surface.state().canUndo).toBe(false);
    expect([doc.yOf('Beta'), doc.yOf('Gamma')]).toEqual([base[0]! + 24, base[1]! + 24]);
    expect(doc.editor.exec({ type: 'redo' }).ok).toBe(true);
    expect(doc.yOf('Beta!')).toBe(base[0]! + 24);
    expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(await bytesOf(doc)).toEqual(plain);

    const reopened = open(await bytesOf(doc));
    try {
      expect([reopened.yOf('Beta'), reopened.yOf('Gamma')]).toEqual(base);
    } finally {
      reopened.close();
    }
  } finally {
    doc.close();
  }
});

test('a destroyed surface ignores reservations', () => {
  const doc = open(docx(p('Alpha')));
  const id = doc.idOf('Alpha');
  doc.close();
  expect(() => doc.surface.setBlockReservations(new Map([[id, 10]]))).not.toThrow();
});

test('a block above the view that learns its height leaves the line of the reader in place', async () => {
  const scroller = globalThis.document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperties(scroller, {
    clientHeight: { value: 500 },
    scrollHeight: { value: 1_000_000 },
  });
  const container = globalThis.document.createElement('div');
  scroller.append(container);
  globalThis.document.body.append(scroller);
  const document = docx(Array.from({ length: 200 }, (_, index) => p(`Line ${index}`)).join(''));
  const editor = createDocxEditor({ container, document });
  const surface = editor.surface!;
  try {
    const ids = surface.session.paragraphIds();
    const scale = (editor.getZoom() * 96) / 72;
    const heightOf = (index: number) => {
      const layout = surface.layout();
      const caret = caretAt(layout, { paragraphId: ids[index]!, offset: 0 })!;
      return pagesOf(layout).page(caret.pageIndex)!.top + caret.y;
    };
    // Its distance from the top of the viewport, in pixels.
    const seen = (index: number) => heightOf(index) * scale - scroller.scrollTop;
    scroller.scrollTop = heightOf(120) * scale - 100;
    scroller.dispatchEvent(new Event('scroll'));
    await settle();
    const [line, offset] = [seen(120), scroller.scrollTop];
    surface.setBlockReservations(new Map([[ids[3]!, 90]]));
    await settle();
    expect(scroller.scrollTop).not.toBe(offset);
    expect(seen(120)).toBeCloseTo(line, 0);
    // One below the view moves nothing.
    const held = scroller.scrollTop;
    surface.setBlockReservations(
      new Map([
        [ids[3]!, 90],
        [ids[190]!, 90],
      ])
    );
    await settle();
    expect(scroller.scrollTop).toBe(held);
  } finally {
    editor.destroy();
    scroller.remove();
  }
});
