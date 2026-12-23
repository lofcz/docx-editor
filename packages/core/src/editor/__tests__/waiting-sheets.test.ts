// A key paints the sheets in view. One beside them that changed waits for a pause, a scroll, or
// the caret, and then shows the same as a sheet painted from the start.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { paintSemanticLayout } from '../../output/semantic-paint.ts';
import type { SurfacePaintObserver } from '../surface-paint-observer.ts';
import { docx } from './paginated-surface-fixtures.ts';
import { checkPaintedText } from './painted-text-check.ts';

/** Paragraph 35 stands in a content control on the second sheet. */
const body = (length: number): string =>
  Array.from({ length }, (_, index) => {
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
function mount(observer?: SurfacePaintObserver, paragraphs = 200) {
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
  const editor = createDocxEditor({ container, document: docx(body(paragraphs)) });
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
  const text = (index: number) =>
    sheet(index)?.querySelector('.docx-page-content')?.textContent ?? '';
  const fresh = (index: number) => {
    const host = document.createElement('div');
    paintSemanticLayout(host, surface.layout(), { scale: 1 });
    return host.querySelector(`[data-page-index="${index}"] .docx-page-content`)!.textContent;
  };
  /** The sheets beside the view are built after the frames that follow. */
  const built = async (index: number) => {
    const whole = fresh(index)!;
    for (let step = 0; step < 200 && text(index) !== whole; step += 1) await pause(5);
    expect(text(index)).toBe(whole);
  };
  /** What is wrong about the text in view, or on a finished sheet. */
  const wrong = () => checkPaintedText(surface, container).difference;
  return { editor, surface, scroller, goTo, first, sheet, text, fresh, built, wrong };
}

const frame = () => new Promise<void>((done) => requestAnimationFrame(() => done()));
const pause = (ms: number) => new Promise<void>((done) => setTimeout(done, ms));

test('an Enter leaves the sheet out of view until the reader scrolls', async () => {
  const { surface, scroller, sheet, text, fresh, built } = mount();
  await built(2);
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
  // No clock paints it. The first bit of a scroll does, before the sheet comes into view.
  await pause(400);
  expect(text(2)).toBe(before);
  scroller.scrollTop += 1;
  await built(2);
  expect(sheet(2)).toBe(element);
});

test('an undo that brings a line back over the page break leaves the sheet finished', async () => {
  const { editor, surface, sheet, text, fresh, built } = mount();
  await built(1);
  await built(2);
  const before = fresh(1)!;
  for (let round = 0; round < 2; round += 1) {
    surface.splitParagraph();
    expect(fresh(1)).not.toBe(before);
    expect(text(1)).toBe(fresh(1));
    // The line comes back to the foot of the sheet, which is below the view.
    expect(editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(fresh(1)).toBe(before);
    expect(text(1)).toBe(before);
    expect(sheet(1).hasAttribute('data-docx-unfinished')).toBe(false);
  }
});

test('a sheet in view that a key changed for the most part gets the rest without a scroll', async () => {
  const { editor, surface, scroller, goTo, sheet, text, fresh, built, wrong } = mount();
  await built(1);
  await built(2);
  const pages = surface.layout().pages;
  const last = pages[4]!.fragments.at(-1)!;
  if (last.kind !== 'paragraph') throw new Error('no paragraph');
  const { anchor } = surface.state().selection;
  surface.setSelection({ anchor, head: { paragraphId: last.paragraphId, offset: 0 } });
  // Back from the end of the selection to the top of the sheet: half of it is below the view.
  goTo(1);
  scroller.scrollTop -= 450;
  await built(1);
  expect(surface.deleteSelection()).toBe(true);
  // The text comes from sheets that were not built. What is in view stands at once.
  expect(wrong()).toBe(null);
  expect(text(1)).not.toBe(fresh(1));
  expect(sheet(1).hasAttribute('data-docx-unfinished')).toBe(true);
  await built(1);
  expect(sheet(1).hasAttribute('data-docx-unfinished')).toBe(false);
  // The undo paints once. Nothing but its own steps finishes the sheet.
  expect(editor.exec({ type: 'undo' }).ok).toBe(true);
  expect(wrong()).toBe(null);
  expect(sheet(1).hasAttribute('data-docx-unfinished')).toBe(true);
  await built(1);
  expect(sheet(1).hasAttribute('data-docx-unfinished')).toBe(false);
});

test('a scroll and the caret bring a waiting sheet up to date at once', async () => {
  const { surface, goTo, first, text, fresh, built, wrong } = mount();
  await built(2);
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  goTo(2);
  await frame();
  await frame();
  expect(wrong()).toBe(null);
  await built(2);
  goTo(1);
  await built(2);
  surface.setSelection({ anchor: first(1), head: first(1) });
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  surface.setSelection({ anchor: first(2), head: first(2) });
  expect(text(2)).toBe(fresh(2));
});

test('a scroll paints what is in view, and the next sheet grows after each frame', async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const { surface, goTo, sheet, text, fresh, built, wrong } = mount({
    leavesWaitingPages: true,
    beforePaint() {},
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  });
  // At once, while a step still has its first size. A later one can hold a whole sheet of short lines.
  goTo(3);
  await frame();
  const seen: string[] = [];
  const whole = fresh(4)!;
  // What is in view stands at once. The rest of its sheet follows, like the sheets beside it.
  expect(wrong()).toBe(null);
  expect(sheet(3).hasAttribute('data-docx-unfinished')).toBe(true);
  expect(fresh(3)).toContain(text(3));
  for (let step = 0; step < 200 && text(4) !== whole; step += 1) {
    seen.push(text(4));
    if (text(4)) expect(sheet(4).hasAttribute('data-docx-unfinished')).toBe(true);
    await frame();
    expect(wrong()).toBe(null);
  }
  expect(text(3)).toBe(fresh(3));
  expect(text(4)).toBe(whole);
  expect(sheet(4).hasAttribute('data-docx-unfinished')).toBe(false);
  const parts = [...new Set(seen)].filter(Boolean);
  expect(parts.length).toBeGreaterThan(0);
  for (const part of parts) expect(whole.startsWith(part)).toBe(true);
  // A host does not hear of the sheet as a finished one before it is.
  expect(frames.some((waiting) => waiting?.has(4))).toBe(true);
  await built(2);
  // The first sheet, which the view left, rests with what it showed.
  expect([...frames.at(-1)!]).toEqual([0]);

  // Keys go on while a sheet grows, and it ends with the text of the last layout.
  goTo(5);
  await frame();
  const inside = surface.layout().pages[5]!.fragments[4]!;
  if (inside.kind !== 'paragraph') throw new Error('no paragraph');
  const caret = { paragraphId: inside.paragraphId, offset: 1 };
  surface.setSelection({ anchor: caret, head: caret });
  surface.splitParagraph();
  expect(wrong()).toBe(null);
  await built(5);
  await built(6);
});

test('a view that follows the caret wakes no waiting sheet, and a reader who scrolls does', async () => {
  const { editor, surface, scroller, text, fresh, built } = mount();
  await built(2);
  // The last line that stands in view with room to the lower edge.
  const scale = (editor.getZoom() * 96) / 72;
  const page = surface.layout().pages[1]!;
  const edge = (scroller.scrollTop + 500 - 24) / scale;
  const inView = page.fragments.flatMap((block) =>
    block.kind === 'paragraph' &&
    page.contentBox.y + block.lines[0]!.box.y + block.lines[0]!.box.height <= edge
      ? [block]
      : []
  );
  const last = inView.at(-1)!;
  const at = { paragraphId: last.paragraphId, offset: last.range.end };
  surface.setSelection({ anchor: at, head: at });
  const old = text(2);
  for (let key = 0; key < 3; key += 1) {
    const top = scroller.scrollTop;
    surface.splitParagraph();
    expect(scroller.scrollTop).toBeGreaterThan(top);
    await pause(60);
    expect(text(1)).toBe(fresh(1));
    expect(text(2)).toBe(old);
  }
  expect(fresh(2)).not.toBe(old);
  scroller.scrollTop += 5;
  for (let step = 0; step < 100 && text(2) === old; step += 1) await pause(5);
  expect(text(2)).toBe(fresh(2));
});

test('a finished sheet rests away from the view, and a jump back finds it', async () => {
  const { surface, goTo, sheet, text, fresh, built, wrong } = mount(undefined, 170);
  expect(surface.layout().pages).toHaveLength(7);
  const jump = async (index: number) => {
    goTo(index);
    await frame();
    await frame();
    // What is in view is right and never left out by the browser.
    expect(wrong()).toBe(null);
    expect(sheet(index).hasAttribute('data-docx-rests')).toBe(false);
    await built(index);
  };
  await jump(5);
  await built(4);
  const [body, paragraph] = [sheet(5), sheet(5).querySelector('.docx-paragraph-fragment')!];
  /** The step after the frame that shows another sheet lets this one rest. */
  const rests = async (index: number) => {
    const isLeft = () => sheet(index).hasAttribute('data-docx-rests');
    for (let step = 0; step < 200 && !isLeft(); step += 1) await pause(5);
    expect(isLeft()).toBe(true);
  };
  await jump(1);
  await rests(5);
  // Keys, and controls that change their look, leave it alone. It is current once it is seen.
  const old = text(5);
  surface.splitParagraph();
  surface.type('new');
  expect(text(1)).toBe(fresh(1));
  expect(fresh(5)).not.toBe(old);
  expect(text(5)).toBe(old);
  await jump(5);
  expect(sheet(5)).toBe(body);
  await jump(1);
  await jump(5);
  expect(sheet(5)).toBe(body);
  expect(paragraph.isConnected).toBe(sheet(5).contains(paragraph));
});

test('a jump back to a sheet that stands paints nothing before the frame', async () => {
  let paints = 0;
  const { goTo, sheet, built, wrong } = mount({ afterPaint: () => void (paints += 1) }, 170);
  const settled = async () => {
    for (let last = -1; last !== paints; await pause(60)) last = paints;
  };
  for (const index of [5, 1, 5, 1]) {
    goTo(index);
    await frame();
    await built(index);
    await settled();
  }
  expect(sheet(5).hasAttribute('data-docx-rests')).toBe(true);
  const [body, before] = [sheet(5), paints];
  const elements = [...body.querySelectorAll('*')];
  goTo(5);
  await frame();
  expect(paints).toBe(before);
  expect(sheet(5)).toBe(body);
  expect(body.hasAttribute('data-docx-rests')).toBe(false);
  expect(wrong()).toBe(null);
  // The sheets around it follow after the frame. The one with the caret stays as it is.
  await settled();
  expect(paints).toBeGreaterThan(before);
  expect(sheet(1).hasAttribute('data-docx-rests')).toBe(false);
  await built(4);
  expect([...body.querySelectorAll('*')]).toEqual(elements);
  // Then the surface rests, too.
  const last = paints;
  await pause(100);
  expect(paints).toBe(last);
});

test('typed letters let the resting sheets go, and an Enter alone does not', async () => {
  const { surface, goTo, sheet, text, fresh, built } = mount(undefined, 170);
  const count = surface.layout().pages.length;
  const resting = () => {
    const all = Array.from({ length: count }, (_, index) => sheet(index));
    return all.filter((element) => element?.hasAttribute('data-docx-rests')).length;
  };
  for (const index of [6, 4, 1]) {
    goTo(index);
    // The surface follows a scroll in the next frame, also to a sheet that stands already.
    await frame();
    await frame();
    await built(index);
  }
  const before = resting();
  expect(before).toBeGreaterThan(1);
  surface.splitParagraph();
  await pause(100);
  expect(resting()).toBe(before);
  // The letter itself drops none. The frames after it do.
  surface.type('a');
  expect(resting()).toBe(before);
  for (let step = 0; step < 200 && resting() > 0; step += 1) await pause(5);
  expect(resting()).toBe(0);
  expect(text(1)).toBe(fresh(1));
  goTo(6);
  await built(6);
});

test('a long document keeps the sheets that were seen last, up to a bound', async () => {
  const { surface, goTo, sheet, built } = mount(undefined, 1500);
  const count = surface.layout().pages.length;
  expect(count).toBeGreaterThan(50);
  const standing = () =>
    Array.from({ length: count }, (_, index) => index).filter(
      (index) => sheet(index)?.dataset.materialized === 'true'
    );
  for (const index of [5, 45, 10, 40, 15, 35, 20, 30]) {
    goTo(index);
    await built(index);
    await built(index + 1);
  }
  const kept = standing();
  expect(kept.length).toBeGreaterThan(8);
  expect(kept.length).toBeLessThanOrEqual(13);
  for (const index of [30, 20, 35]) expect(kept).toContain(index);
  for (const index of [5, 45]) expect(kept).not.toContain(index);
});

test('a paint that must repaint every sheet names none as waiting', async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const kept: number[][] = [];
  const { surface, scroller, text, fresh, built } = mount({
    leavesWaitingPages: true,
    beforePaint: (retained) => void kept.push([...(retained ?? [])]),
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  });
  await built(2);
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
  scroller.scrollTop += 1;
  await built(2);
  await pause(50);
  expect(frames.at(-1)).toBeUndefined();
});

test('a host that borrows elements gets every sheet up to date until it says otherwise', async () => {
  for (const leavesWaitingPages of [undefined, true]) {
    const frames: (ReadonlySet<number> | undefined)[] = [];
    const kept: number[][] = [];
    const { surface, scroller, text, fresh, built } = mount({
      ...(leavesWaitingPages ? { leavesWaitingPages } : {}),
      beforePaint: (retained) => void kept.push([...(retained ?? [])]),
      afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
    });
    await built(2);
    surface.splitParagraph();
    expect(text(2) === fresh(2)).toBe(!leavesWaitingPages);
    expect([...(frames.at(-1) ?? [])]).toEqual(leavesWaitingPages ? [2] : []);
    expect(kept.at(-1)!.includes(2)).toBe(!!leavesWaitingPages);
    scroller.scrollTop += 1;
    await built(2);
    await pause(50);
    expect(frames.at(-1)).toBeUndefined();
  }
});
