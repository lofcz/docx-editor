import { expect, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { docx, p } from '../../automation/__tests__/support/protocol.ts';
import { createBlockReservationState } from '../../layout/block-reservations.ts';
import { paragraphTextOf } from '../../store/store/tree-op-apply.ts';

function open(document: Uint8Array) {
  const container = globalThis.document.createElement('div');
  globalThis.document.body.append(container);
  const editor = createDocxEditor({ container, document });
  const surface = editor.surface!;
  const idOf = (prefix: string) =>
    surface.session
      .paragraphIds()
      .find((id) => paragraphTextOf(surface.session.part(), id)?.startsWith(prefix))!;
  /** The number of lines of one paragraph on each page that holds it. */
  const linesOn = (prefix: string) => {
    surface.flushPendingInput();
    const id = idOf(prefix);
    return surface.layout().pages.map((page) =>
      page.fragments.reduce(
        (sum, fragment) =>
          fragment.kind === 'paragraph' && fragment.paragraphId === id
            ? sum + fragment.lines.length
            : sum,
        0
      )
    );
  };
  /** Space between a paragraph's last line and the end of the page's text area, in points. */
  const below = (prefix: string) => {
    surface.flushPendingInput();
    const id = idOf(prefix);
    const page = surface
      .layout()
      .pages.findLast((entry) =>
        entry.fragments.some((f) => f.kind === 'paragraph' && f.paragraphId === id)
      )!;
    const fragment = page.fragments.findLast(
      (f) => f.kind === 'paragraph' && f.paragraphId === id
    )!;
    if (fragment.kind !== 'paragraph') throw new Error('Missing paragraph');
    const line = fragment.lines.at(-1)!;
    return page.contentBox.height - line.box.y - line.box.height;
  };
  return {
    surface,
    idOf,
    linesOn,
    below,
    close: () => {
      editor.destroy();
      container.remove();
    },
  };
}

const settle = () => new Promise((resolve) => setTimeout(resolve, 20));
const BODY = 'Padding of the frame around this text stays with its last lines. '.repeat(9).trim();
const filler = (count: number) =>
  Array.from({ length: count }, (_, index) => p(`Line ${index + 1}`)).join('');

/** A document whose long paragraph ends within one line of the bottom of the first page. */
function nearPageEnd() {
  for (let count = 10; count < 60; count += 1) {
    const doc = open(docx(filler(count) + p(BODY) + p('Next')));
    const lines = doc.linesOn('Padding');
    if (lines[0]! >= 5 && lines.length === 1) {
      const line = doc.surface.layout().pages[0]!.fragments.at(-1)!;
      if (doc.below('Padding') < line.box.height * 2.5) return doc;
    }
    if (lines.length > 1 && lines[1]! > 0) {
      doc.close();
      break;
    }
    doc.close();
  }
  throw new Error('No filler places the paragraph at the end of the page.');
}

test('a paragraph with bottom view room splits, and the room stays with its last lines', async () => {
  const doc = nearPageEnd();
  try {
    const total = doc.linesOn('Padding')[0]!;
    const room = Math.ceil(doc.below('Padding')) + 4;
    doc.surface.setBlockInsets(
      new Map([[doc.idOf('Padding'), { left: 0, right: 0, bottom: room }]])
    );
    await settle();
    const [here, there] = doc.linesOn('Padding');
    // Widow control (w:widowControl) sends two lines on with the room. The rest stay.
    expect(there).toBe(2);
    expect(here).toBe(total - 2);
    expect(doc.below('Padding')).toBeGreaterThanOrEqual(room);
  } finally {
    doc.close();
  }
});

test('w:keepLines still moves a paragraph with bottom view room whole', async () => {
  const plain = nearPageEnd();
  const count = plain.surface.session.paragraphIds().length - 2;
  const room = Math.ceil(plain.below('Padding')) + 4;
  plain.close();
  const kept = p(BODY).replace('<w:p>', '<w:p><w:pPr><w:keepLines/></w:pPr>');
  const doc = open(docx(filler(count) + kept + p('Next')));
  try {
    const total = doc.linesOn('Padding')[0]!;
    doc.surface.setBlockInsets(
      new Map([[doc.idOf('Padding'), { left: 0, right: 0, bottom: room }]])
    );
    await settle();
    expect(doc.linesOn('Padding')).toEqual([0, total]);
  } finally {
    doc.close();
  }
});

test('typing in a split padded paragraph lays out as a fresh open does', async () => {
  const doc = nearPageEnd();
  try {
    const count = doc.surface.session.paragraphIds().length - 2;
    const room = Math.ceil(doc.below('Padding')) + 4;
    const inset = (target: ReturnType<typeof open>) =>
      target.surface.setBlockInsets(
        new Map([[target.idOf('Padding'), { left: 0, right: 0, bottom: room }]])
      );
    const shape = (target: ReturnType<typeof open>) => {
      target.surface.flushPendingInput();
      return target.surface.layout().pages.map((page) =>
        page.fragments.map((fragment) => ({
          y: Math.round(fragment.box.y * 1000),
          height: Math.round(fragment.box.height * 1000),
          lines: fragment.kind === 'paragraph' ? fragment.lines.length : -1,
        }))
      );
    };
    inset(doc);
    await settle();
    const id = doc.idOf('Padding');
    let text = BODY;
    // The start, the middle, and the end: each edit can reuse a different part of the paragraph.
    for (const at of [8, Math.floor(BODY.length / 2), BODY.length - 1]) {
      const added = ' More words here make the text longer.';
      doc.surface.setSelection({
        anchor: { paragraphId: id, offset: at },
        head: { paragraphId: id, offset: at },
      });
      doc.surface.type(added);
      text = text.slice(0, at) + added + text.slice(at);
      await settle();
      const fresh = open(docx(filler(count) + p(text) + p('Next')));
      try {
        inset(fresh);
        await settle();
        expect(shape(doc)).toEqual(shape(fresh));
      } finally {
        fresh.close();
      }
    }
  } finally {
    doc.close();
  }
});

test('vertical view room has its own limit, larger than a side inset', () => {
  const state = createBlockReservationState();
  state.setInsets(new Map([['a', { left: 9999, right: 0, top: 500, bottom: 700 }]]));
  expect(state.option()!.insetOf?.('a')).toEqual({ left: 324, right: 0, top: 500, bottom: 700 });
});
