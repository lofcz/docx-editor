// A key paints the sheets in view. One beside them that changed waits for a pause, a scroll, or
// the caret, and then shows the same as a sheet painted from the start.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { paintSemanticLayout } from '../../output/semantic-paint.ts';
import type { SurfacePaintObserver } from '../surface-paint-observer.ts';
import { docx } from './paginated-surface-fixtures.ts';

/** Paragraph 35 stands in a content control on the second sheet. */
const BODY = Array.from({ length: 200 }, (_, index) => {
  const paragraph = `<w:p><w:r><w:t>paragraph ${index}</w:t></w:r></w:p>`;
  return index === 35
    ? `<w:sdt><w:sdtPr><w:alias w:val="Box"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>`
    : paragraph;
}).join('');

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

/** An editor whose view shows the middle of the second sheet, with the caret there. */
function mount(observer?: SurfacePaintObserver) {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  let scrollTop = 0;
  Object.defineProperties(scroller, {
    clientHeight: { value: 500, configurable: true },
    scrollHeight: { value: 1_000_000, configurable: true },
    scrollTop: {
      get: () => scrollTop,
      set: (next: number) => {
        scrollTop = next;
        scroller.dispatchEvent(new Event('scroll'));
      },
      configurable: true,
    },
  });
  const editor = createDocxEditor({ container, document: docx(BODY) });
  const surface = editor.surface!;
  cleanups.push(() => {
    editor.destroy();
    scroller.remove();
  });
  const pages = surface.layout().pages;
  const scale = (editor.getZoom() * 96) / 72;
  const goTo = (index: number) => {
    scroller.scrollTop = (pages[index]!.box.y + 200) * scale;
  };
  const first = (index: number) => {
    const block = surface.layout().pages[index]!.fragments[4]!;
    if (block.kind !== 'paragraph') throw new Error('no paragraph');
    return { paragraphId: block.paragraphId, offset: 2 };
  };
  goTo(1);
  surface.setSelection({ anchor: first(1), head: first(1) });
  editor.focus();
  if (observer) surface.observePaint(observer);
  const sheet = (index: number) =>
    container.querySelector<HTMLElement>(`.docx-page[data-page-index="${index}"]`)!;
  const text = (index: number) => sheet(index).querySelector('.docx-page-content')!.textContent;
  const fresh = (index: number) => {
    const host = document.createElement('div');
    paintSemanticLayout(host, surface.layout(), { scale: 1 });
    return host.querySelector(`[data-page-index="${index}"] .docx-page-content`)!.textContent;
  };
  return { editor, surface, goTo, first, sheet, text, fresh };
}

const frame = () => new Promise<void>((done) => requestAnimationFrame(() => done()));
const pause = (ms: number) => new Promise<void>((done) => setTimeout(done, ms));

test('an Enter leaves the sheet out of view for the pause after the keys', async () => {
  const { surface, sheet, text, fresh } = mount();
  await frame();
  const before = text(2);
  const element = sheet(2);
  expect(before).toBe(fresh(2));
  surface.splitParagraph();
  expect(text(1)).toBe(fresh(1));
  expect(fresh(2)).not.toBe(before);
  expect(text(2)).toBe(before);
  // Keys that follow keep it waiting, and the sheet in view is right after each of them.
  surface.type('a');
  surface.splitParagraph();
  expect(text(1)).toBe(fresh(1));
  expect(text(2)).toBe(before);
  await pause(500);
  expect(text(2)).toBe(fresh(2));
  expect(sheet(2)).toBe(element);
});

test('a scroll and the caret bring a waiting sheet up to date at once', async () => {
  const { surface, goTo, first, text, fresh } = mount();
  await frame();
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  goTo(2);
  await frame();
  await frame();
  expect(text(2)).toBe(fresh(2));
  goTo(1);
  await frame();
  await frame();
  surface.setSelection({ anchor: first(1), head: first(1) });
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  surface.setSelection({ anchor: first(2), head: first(2) });
  expect(text(2)).toBe(fresh(2));
});

test('a paint that must repaint every sheet names none as waiting', async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const kept: number[][] = [];
  const { surface, text, fresh } = mount({
    leavesWaitingPages: true,
    beforePaint: (retained) => void kept.push([...(retained ?? [])]),
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  });
  await frame();
  surface.splitParagraph();
  expect([...frames.at(-1)!]).toEqual([2]);
  // The caret enters a control: the outlines of the controls change on every sheet.
  const inside = surface
    .layout()
    .pages[1]!.fragments.flatMap((block) => (block.kind === 'paragraph' ? [block] : []))
    .find((block) => block.lines[0]!.spans.some((span) => span.text.includes('35')))!;
  const caret = { paragraphId: inside.paragraphId, offset: 1 };
  const paints = frames.length;
  surface.setSelection({ anchor: caret, head: caret });
  expect(frames.length).toBeGreaterThan(paints);
  // The host is told the same thing before and after the paint, and it is true.
  const waiting = [...(frames.at(-1) ?? [])];
  expect(kept.at(-1)!.includes(2)).toBe(waiting.includes(2));
  expect(text(2) === fresh(2)).toBe(!waiting.includes(2));
  await pause(500);
  expect(text(2)).toBe(fresh(2));
  expect(frames.at(-1)).toBeUndefined();
});

test('a host that borrows elements gets every sheet up to date until it says otherwise', async () => {
  for (const leavesWaitingPages of [undefined, true]) {
    const frames: (ReadonlySet<number> | undefined)[] = [];
    const kept: number[][] = [];
    const { surface, text, fresh } = mount({
      ...(leavesWaitingPages ? { leavesWaitingPages } : {}),
      beforePaint: (retained) => void kept.push([...(retained ?? [])]),
      afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
    });
    await frame();
    surface.splitParagraph();
    expect(text(2) === fresh(2)).toBe(!leavesWaitingPages);
    expect([...(frames.at(-1) ?? [])]).toEqual(leavesWaitingPages ? [2] : []);
    expect(kept.at(-1)!.includes(2)).toBe(!!leavesWaitingPages);
    await pause(500);
    expect(text(2)).toBe(fresh(2));
    expect(frames.at(-1)).toBeUndefined();
  }
});
