// A key paints the sheets in view. One beside them that changed waits for a pause, a scroll, or
// the caret, and then shows the same as a sheet painted from the start.
import { GlobalRegistrator } from "@happy-dom/global-registrator";
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, expect, test } from "bun:test";
import { createDocxEditor } from "../docx-editor.ts";
import { paintSemanticLayout } from "../../output/semantic-paint.ts";
import type { SurfacePaintObserver } from "../surface-paint-observer.ts";
import { docx } from "./paginated-surface-fixtures.ts";

/** Paragraph 35 stands in a content control on the second sheet. */
const body = (length: number) =>
  Array.from({ length }, (_, index) => {
    const paragraph = `<w:p><w:r><w:t>paragraph ${index}</w:t></w:r></w:p>`;
    return index === 35
      ? `<w:sdt><w:sdtPr><w:alias w:val="Box"/><w:id w:val="7"/></w:sdtPr><w:sdtContent>${paragraph}</w:sdtContent></w:sdt>`
      : paragraph;
  }).join("");

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

/** An editor whose view shows the middle of the second sheet, with the caret there. */
function mount(observer?: SurfacePaintObserver, paragraphs = 200) {
  const scroller = document.createElement("div");
  scroller.className = "docx-editor__scroll-container";
  const container = document.createElement("div");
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
        scroller.dispatchEvent(new Event("scroll"));
      },
      configurable: true,
    },
  });
  const editor = createDocxEditor({
    container,
    document: docx(body(paragraphs)),
  });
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
    if (block.kind !== "paragraph") throw new Error("no paragraph");
    return { paragraphId: block.paragraphId, offset: 2 };
  };
  goTo(1);
  surface.setSelection({ anchor: first(1), head: first(1) });
  editor.focus();
  if (observer) surface.observePaint(observer);
  const sheet = (index: number) =>
    container.querySelector<HTMLElement>(
      `.docx-page[data-page-index="${index}"]`,
    )!;
  const text = (index: number) =>
    sheet(index)?.querySelector(".docx-page-content")?.textContent ?? "";
  const fresh = (index: number) => {
    const host = document.createElement("div");
    paintSemanticLayout(host, surface.layout(), { scale: 1 });
    return host.querySelector(
      `[data-page-index="${index}"] .docx-page-content`,
    )!.textContent;
  };
  /** The sheets beside the view are built after the frames that follow. */
  const built = async (index: number) => {
    const whole = fresh(index)!;
    for (let step = 0; step < 200 && text(index) !== whole; step += 1)
      await pause(5);
    expect(text(index)).toBe(whole);
  };
  return { editor, surface, scroller, goTo, first, sheet, text, fresh, built };
}

const frame = () =>
  new Promise<void>((done) => requestAnimationFrame(() => done()));
const pause = (ms: number) => new Promise<void>((done) => setTimeout(done, ms));

test("an Enter leaves the sheet out of view for the pause after the keys", async () => {
  const { surface, sheet, text, fresh, built } = mount();
  await built(2);
  const before = text(2);
  const element = sheet(2);
  expect(before).toBe(fresh(2));
  surface.splitParagraph();
  expect(text(1)).toBe(fresh(1));
  expect(fresh(2)).not.toBe(before);
  expect(text(2)).toBe(before);
  // Keys that follow keep it waiting, and the sheet in view is right after each of them.
  surface.type("a");
  surface.splitParagraph();
  expect(text(1)).toBe(fresh(1));
  expect(text(2)).toBe(before);
  await pause(2300);
  expect(text(2)).toBe(fresh(2));
  expect(sheet(2)).toBe(element);
});

test("a scroll and the caret bring a waiting sheet up to date at once", async () => {
  const { surface, goTo, first, text, fresh, built } = mount();
  await built(2);
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  goTo(2);
  await frame();
  await frame();
  expect(text(2)).toBe(fresh(2));
  goTo(1);
  await built(2);
  surface.setSelection({ anchor: first(1), head: first(1) });
  surface.splitParagraph();
  expect(text(2)).not.toBe(fresh(2));
  surface.setSelection({ anchor: first(2), head: first(2) });
  expect(text(2)).toBe(fresh(2));
});

test("a scroll paints what is in view, and the next sheet grows after each frame", async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const { surface, goTo, sheet, text, fresh } = mount({
    leavesWaitingPages: true,
    beforePaint() {},
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  });
  await frame();
  goTo(3);
  await frame();
  const seen: string[] = [];
  const whole = fresh(4)!;
  // The sheet in view is whole at once.
  expect(text(3)).toBe(fresh(3));
  for (let step = 0; step < 200 && text(4) !== whole; step += 1) {
    seen.push(text(4));
    if (text(4))
      expect(sheet(4).hasAttribute("data-docx-unfinished")).toBe(true);
    await frame();
    expect(text(3)).toBe(fresh(3));
  }
  expect(text(4)).toBe(whole);
  expect(sheet(4).hasAttribute("data-docx-unfinished")).toBe(false);
  const parts = [...new Set(seen)].filter(Boolean);
  expect(parts.length).toBeGreaterThan(0);
  for (const part of parts) expect(whole.startsWith(part)).toBe(true);
  // A host does not hear of the sheet as a finished one before it is.
  expect(frames.some((waiting) => waiting?.has(4))).toBe(true);
  await pause(100);
  expect(frames.at(-1)?.has(4) ?? false).toBe(false);
  expect(text(2)).toBe(fresh(2));

  // Keys go on while a sheet grows, and it ends with the text of the last layout.
  goTo(5);
  await frame();
  const inside = surface.layout().pages[5]!.fragments[4]!;
  if (inside.kind !== "paragraph") throw new Error("no paragraph");
  const caret = { paragraphId: inside.paragraphId, offset: 1 };
  surface.setSelection({ anchor: caret, head: caret });
  surface.splitParagraph();
  expect(text(5)).toBe(fresh(5));
  await pause(2500);
  expect(text(6)).toBe(fresh(6));
});

test("a view that follows the caret wakes no waiting sheet, and a reader who scrolls does", async () => {
  const { editor, surface, scroller, text, fresh, built } = mount();
  await built(2);
  // The last line that stands in view with room to the lower edge.
  const scale = (editor.getZoom() * 96) / 72;
  const page = surface.layout().pages[1]!;
  const edge = (scroller.scrollTop + 500 - 24) / scale;
  const inView = page.fragments.flatMap((block) =>
    block.kind === "paragraph" &&
    page.contentBox.y + block.lines[0]!.box.y + block.lines[0]!.box.height <=
      edge
      ? [block]
      : [],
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

test("a short document is completed at rest, and its sheets stay when the view leaves", async () => {
  const { surface, goTo, sheet, text, fresh, built } = mount(undefined, 170);
  expect(surface.layout().pages).toHaveLength(7);
  for (let index = 0; index < 7; index += 1) await built(index);
  const elements = Array.from(
    { length: 7 },
    (_, index) => sheet(index).firstElementChild,
  );
  goTo(6);
  await frame();
  await frame();
  goTo(0);
  await frame();
  await frame();
  for (let index = 0; index < 7; index += 1)
    expect(sheet(index).firstElementChild).toBe(elements[index]!);
  // A key brings no far sheet up to date, also not in the pause. Its turn is when it comes near.
  goTo(1);
  await frame();
  surface.splitParagraph();
  const old = text(5);
  expect(old).not.toBe(fresh(5));
  await pause(2300);
  expect(text(2)).toBe(fresh(2));
  expect(text(5)).toBe(old);
  goTo(5);
  await frame();
  await frame();
  expect(text(5)).toBe(fresh(5));
});

test("a long document keeps the sheets around the view and drops the others", async () => {
  const { surface, goTo, sheet, built } = mount(undefined, 1500);
  const count = surface.layout().pages.length;
  expect(count).toBeGreaterThan(50);
  await built(2);
  await pause(2300);
  const materialized = () =>
    Array.from({ length: count }, (_, index) => index).filter(
      (index) => sheet(index)?.dataset.materialized === "true",
    );
  // Nothing far from the view is built ahead.
  expect(materialized().every((index) => index <= 3)).toBe(true);
  for (const index of [4, 6, 8, 10, 12, 14, 16, 18, 20]) {
    goTo(index);
    await built(index + 1);
  }
  const kept = materialized();
  expect(kept.length).toBeGreaterThan(8);
  expect(kept.length).toBeLessThanOrEqual(12);
  expect(kept).toContain(18);
  goTo(50);
  await built(51);
  // What is left stands around the view and around the caret.
  expect(materialized().filter((index) => index > 12 && index < 38)).toEqual(
    [],
  );
});

test("a paint that must repaint every sheet names none as waiting", async () => {
  const frames: (ReadonlySet<number> | undefined)[] = [];
  const kept: number[][] = [];
  const { surface, text, fresh, built } = mount({
    leavesWaitingPages: true,
    beforePaint: (retained) => void kept.push([...(retained ?? [])]),
    afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
  });
  await built(2);
  surface.splitParagraph();
  expect(frames.at(-1)!.has(2)).toBe(true);
  // The caret enters a control: the outlines of the controls change on every sheet.
  const inside = surface
    .layout()
    .pages[1]!.fragments.flatMap((block) =>
      block.kind === "paragraph" ? [block] : [],
    )
    .find((block) =>
      block.lines[0]!.spans.some((span) => span.text.includes("35")),
    )!;
  const caret = { paragraphId: inside.paragraphId, offset: 1 };
  const paints = frames.length;
  surface.setSelection({ anchor: caret, head: caret });
  expect(frames.length).toBeGreaterThan(paints);
  // The host is told the same thing before and after the paint, and it is true.
  const waiting = [...(frames.at(-1) ?? [])];
  expect(kept.at(-1)!.includes(2)).toBe(waiting.includes(2));
  expect(text(2) === fresh(2)).toBe(!waiting.includes(2));
  await pause(2300);
  expect(text(2)).toBe(fresh(2));
  expect(frames.at(-1)?.has(2) ?? false).toBe(false);
});

test("a host that borrows elements gets every sheet up to date until it says otherwise", async () => {
  for (const leavesWaitingPages of [undefined, true]) {
    const frames: (ReadonlySet<number> | undefined)[] = [];
    const kept: number[][] = [];
    const { surface, text, fresh, built } = mount({
      ...(leavesWaitingPages ? { leavesWaitingPages } : {}),
      beforePaint: (retained) => void kept.push([...(retained ?? [])]),
      afterPaint: ({ waitingPages }) => void frames.push(waitingPages),
    });
    await built(2);
    surface.splitParagraph();
    expect(text(2) === fresh(2)).toBe(!leavesWaitingPages);
    expect(frames.at(-1)?.has(2) ?? false).toBe(!!leavesWaitingPages);
    if (!leavesWaitingPages) expect(frames.at(-1)).toBeUndefined();
    expect(kept.at(-1)!.includes(2)).toBe(!!leavesWaitingPages);
    await pause(2300);
    expect(text(2)).toBe(fresh(2));
    expect(frames.at(-1)?.has(2) ?? false).toBe(false);
  }
});
