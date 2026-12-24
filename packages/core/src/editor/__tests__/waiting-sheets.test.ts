// A key paints the sheets in view. One beside them that changed waits for the rest of the writer, a
// scroll, or the caret, and then shows the same as a sheet painted from the start. The rest also
// builds the sheets that are missing.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, spyOn, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { paintSemanticLayout } from '../../output/semantic-paint.ts';
import { setDeferredLayoutForTest } from '../surface-deferred-layout.ts';
import type { SurfacePaintObserver } from '../surface-paint-observer.ts';
import { docx } from './paginated-surface-fixtures.ts';
import { checkPaintedText } from './painted-text-check.ts';

/** Paragraph 35 stands in a content control on the second sheet. `runs` make a line heavier. */
const body = (length: number, runs: number): string =>
  Array.from({ length }, (_, index) => {
    const more = Array.from(
      { length: runs - 1 },
      (_, at) => `<w:r>${at % 2 ? '' : '<w:rPr><w:b/></w:rPr>'}<w:t>${at}</w:t></w:r>`
    ).join('');
    const paragraph = `<w:p><w:r><w:t>paragraph ${index}</w:t></w:r>${more}</w:p>`;
    return index === 35
      ? `<w:sdt><w:sdtPr><w:alias w:val="Box"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>`
      : paragraph;
  }).join('');

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

/** An editor whose view shows the middle of the second sheet, with the caret there. */
function mount(observer?: SurfacePaintObserver, paragraphs = 200, runs = 1) {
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
  const editor = createDocxEditor({ container, document: docx(body(paragraphs, runs)) });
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
/** Keys that follow each other: no rest comes between them, however long the machine takes. */
async function writing(keys: () => Promise<void>) {
  const time = performance.now();
  const clock = spyOn(performance, 'now').mockImplementation(() => time);
  try {
    await keys();
  } finally {
    clock.mockRestore();
  }
}

test('an Enter leaves the sheet out of view until the reader scrolls or the writer rests', async () => {
  const { surface, scroller, sheet, text, fresh, built } = mount();
  await built(2);
  const before = text(2);
  const element = sheet(2);
  expect(before).toBe(fresh(2));
  await writing(async () => {
    surface.splitParagraph();
    expect(text(1)).toBe(fresh(1));
    expect(fresh(2)).not.toBe(before);
    expect(text(2)).toBe(before);
    // Keys that follow keep it waiting, and the sheet in view is right after each of them.
    surface.type('a');
    surface.splitParagraph();
    expect(text(1)).toBe(fresh(1));
    expect(text(2)).toBe(before);
    for (const letter of 'letters') {
      await pause(10);
      surface.type(letter);
      expect(text(2)).toBe(before);
    }
  });
  // The first bit of a scroll paints it, before the sheet comes into view.
  scroller.scrollTop += 1;
  await built(2);
  expect(sheet(2)).toBe(element);
  // And so does the rest, when nobody scrolls. A sheet that an undo brings back stays as it is.
  surface.splitParagraph();
  const [old, paragraph] = [text(2), element.querySelector('.docx-paragraph-fragment')];
  expect(old).not.toBe(fresh(2));
  await pause(450);
  expect(text(2)).toBe(old);
  surface.undo();
  expect(fresh(2)).toBe(old);
  expect(element.querySelector('.docx-paragraph-fragment')).toBe(paragraph);
  surface.splitParagraph();
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  await built(2);
  expect(sheet(2)).toBe(element);
});

/** Until every sheet but those near the view has been built and rests. */
async function complete(sheet: (index: number) => HTMLElement | undefined, count: number) {
  const open = () =>
    Array.from({ length: count }, (_, index) => sheet(index)).filter(
      (element) =>
        element?.dataset.materialized !== 'true' || element.hasAttribute('data-docx-unfinished')
    ).length;
  for (let step = 0; step < 1000 && open() > 0; step += 1) await pause(5);
  expect(open()).toBe(0);
  // The last one rests with the paint after it.
  await pause(100);
}

test('the rest builds the sheets of a lesson, and a first jump paints nothing before the frame', async () => {
  let paints = 0;
  const { surface, goTo, sheet, text, fresh, wrong } = mount(
    { afterPaint: () => void (paints += 1) },
    170
  );
  const count = surface.layout().pages.length;
  expect(count).toBe(7);
  await complete(sheet, count);
  for (let index = 0; index < count; index += 1) expect(text(index)).toBe(fresh(index));
  // Nobody has typed: the browser paints all of them.
  for (let index = 0; index < count; index += 1)
    expect(sheet(index).hasAttribute('data-docx-rests')).toBe(false);
  // Then the surface rests, too.
  const before = paints;
  await pause(400);
  expect(paints).toBe(before);
  goTo(6);
  await frame();
  expect(paints).toBe(before);
  expect(wrong()).toBe(null);
});

test('a key ends the building until the next rest, and what an edit changed is brought up to date', async () => {
  let paints = 0;
  const { surface, sheet, text, fresh } = mount({ afterPaint: () => void (paints += 1) }, 170);
  const begun = () => sheet(4)?.hasAttribute('data-docx-unfinished') || !!text(4);
  for (let step = 0; step < 1000 && !begun(); step += 1) await pause(1);
  // Between keys that follow each other nothing is painted.
  await writing(async () => {
    for (const letter of 'letters') {
      surface.type(letter);
      const typed = paints;
      await pause(20);
      expect(paints).toBe(typed);
    }
  });
  await complete(sheet, 7);
  // An Enter moves a line over every page break below it, also when those pages are laid out later.
  const body = sheet(5);
  const restore = setDeferredLayoutForTest(1, 0);
  cleanups.push(restore);
  surface.splitParagraph();
  surface.type('b');
  expect(text(5)).not.toBe(fresh(5));
  for (let step = 0; step < 1000 && text(6) !== fresh(6); step += 1) await pause(5);
  for (let index = 0; index < 7; index += 1) expect(text(index)).toBe(fresh(index));
  expect(sheet(5)).toBe(body);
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
  const host: SurfacePaintObserver = {
    leavesWaitingPages: true,
    beforePaint() {},
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  };
  // The first step takes a sheet of plain lines whole. These are a little too heavy for it.
  const { surface, goTo, sheet, text, fresh, built, wrong } = mount(host, 200, 9);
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
  await writing(async () => {
    for (let key = 0; key < 3; key += 1) {
      const top = scroller.scrollTop;
      surface.splitParagraph();
      expect(scroller.scrollTop).toBeGreaterThan(top);
      await pause(60);
      expect(text(1)).toBe(fresh(1));
      expect(text(2)).toBe(old);
    }
  });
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
  await jump(1);
  // Keys, and controls that change their look, leave it alone. It is current once it is seen.
  const old = text(5);
  expect(sheet(5).hasAttribute('data-docx-rests')).toBe(false);
  surface.splitParagraph();
  surface.type('new');
  expect(sheet(5).hasAttribute('data-docx-rests')).toBe(true);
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
  const { surface, goTo, sheet, built, wrong } = mount(
    { afterPaint: () => void (paints += 1) },
    170
  );
  const settled = async () => {
    for (let last = -1; last !== paints; await pause(60)) last = paints;
  };
  for (const index of [5, 1, 5, 1]) {
    goTo(index);
    await frame();
    await built(index);
    await settled();
  }
  // Also right after a key, which makes the browser leave the sheet out.
  surface.type('a');
  await settled();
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

test('the browser leaves the resting sheets out from a letter to the next scroll', async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const host: SurfacePaintObserver = {
    leavesWaitingPages: true,
    beforePaint() {},
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  };
  const { surface, goTo, sheet, text, fresh } = mount(host, 170);
  await complete(sheet, 7);
  // A host hears that they are out of its hands.
  expect([4, 5, 6].every((index) => frames.at(-1)?.has(index))).toBe(true);
  const elements = [4, 5, 6].map((index) => sheet(index).querySelector('.docx-paragraph-fragment'));
  for (const letter of 'abc') {
    surface.type(letter);
    await frame();
    for (const index of [4, 5, 6]) expect(sheet(index).hasAttribute('data-docx-rests')).toBe(true);
  }
  // A pause of the writer changes nothing.
  await pause(600);
  expect(text(1)).toBe(fresh(1));
  for (const index of [4, 5, 6]) expect(sheet(index).hasAttribute('data-docx-rests')).toBe(true);
  // The reader who goes to one of them finds the others painted next time.
  goTo(6);
  for (let step = 0; step < 200 && sheet(4).hasAttribute('data-docx-rests'); step += 1)
    await pause(5);
  for (const [at, index] of [4, 5, 6].entries()) {
    expect(sheet(index).hasAttribute('data-docx-rests')).toBe(false);
    expect(sheet(index).querySelector('.docx-paragraph-fragment')).toBe(elements[at]!);
  }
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

test('a jump takes no sheet away before its frame, and the bound holds after it', async () => {
  let sheets: (index: number) => HTMLElement | null = () => null;
  const standing = () =>
    Array.from({ length: 45 }, (_, index) => index).filter(
      (index) => sheets(index)?.dataset.materialized === 'true'
    );
  const frames: number[][] = [];
  const { goTo, sheet, built, wrong } = mount(
    { leavesWaitingPages: true, beforePaint() {}, afterPaint: () => void frames.push(standing()) },
    1500
  );
  sheets = sheet;
  for (const index of [5, 40, 10]) {
    goTo(index);
    await built(index);
    await built(index + 1);
  }
  const settled = async () => {
    for (let last = -1; last !== frames.length; await pause(450)) last = frames.length;
  };
  await settled();
  const before = standing();
  expect(before.length).toBeGreaterThan(8);
  expect(before).not.toContain(30);
  frames.length = 0;
  goTo(30);
  for (let step = 0; step < 200 && frames.length === 0; step += 1) await pause(1);
  expect(frames[0]).toEqual([...before, 30].sort((left, right) => left - right));
  expect(wrong()).toBe(null);
  await built(30);
  await settled();
  expect(standing().length).toBeLessThanOrEqual(13);
  expect(standing()).toContain(30);
}, 60_000);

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
  expect(frames.at(-1)?.has(2) ?? false).toBe(false);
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
    expect(frames.at(-1)?.has(2) ?? false).toBe(false);
  }
});
