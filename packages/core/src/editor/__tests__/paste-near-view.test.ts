// A large paste shows the pages near the view first. The pages below them follow in the background,
// and every pasted paragraph is broken into lines once.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { afterEach, beforeEach, expect, test } from 'bun:test';
import { measuredParagraphTestRecorder } from '../../layout/paragraph-break-request.ts';
import type { PaginatedSurface } from '../paginated-surface.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { setDeferredLayoutForTest } from '../surface-deferred-layout.ts';
import { docx } from './paginated-surface-fixtures.ts';

const PARAGRAPHS = 200;
const SENTENCE = 'Veta popisuje ukol pro zaky v hodine. ';
const TEXT = Array.from(
  { length: PARAGRAPHS },
  (_, number) => `Odstavec ${number}. ${SENTENCE.repeat(12)}`
).join('\n');

let restore = (): void => {};
beforeEach(() => {
  restore = setDeferredLayoutForTest(1, 0);
});
afterEach(() => restore());

function mount(bytes: Uint8Array) {
  const container = document.createElement('div');
  document.body.append(container);
  const opened = mountPaginatedSurface(container, bytes);
  if (!opened.ok) throw new Error(opened.reason);
  return { surface: opened.surface, container };
}

const linesOf = (surface: PaginatedSurface): string[] =>
  surface.publishedLayout().pages.flatMap((page, index) =>
    page.fragments.flatMap((block) =>
      block.kind === 'table'
        ? []
        : block.lines.map(
            ({ spans, box }) => `${index}|${spans.map(({ text }) => text).join('')}|${box.y}`
          )
    )
  );

async function settled(container: HTMLElement): Promise<void> {
  for (let turn = 0; turn < 2000; turn += 1) {
    if (!container.hasAttribute('data-docx-layout-pending')) return;
    await new Promise((resolve) => setTimeout(resolve, 1));
  }
  throw new Error('The pages below the view never came');
}

/** A host that draws a frame around the first paragraph, as the block views of an app do. */
const withFrame = (surface: PaginatedSurface, top: number): void => {
  const [first] = surface.session.paragraphIds();
  surface.setBlockInsets(new Map([[first!, { left: 20, right: 0, top }]]));
  surface.flushPendingInput();
};

for (const framed of [false, true])
  test(`a paste that makes the document long shows the pages near the view first${framed ? ', also for a host with frames' : ''}`, async () => {
    const { surface, container } = mount(docx('<w:p><w:r><w:t>Start</w:t></w:r></w:p>'));
    if (framed) withFrame(surface, 12);
    const paragraphId = surface.session.paragraphIds()[0]!;
    const caret = { paragraphId, offset: 5 };
    surface.setSelection({ anchor: caret, head: caret });
    const measured = measuredParagraphTestRecorder();
    try {
      expect(surface.pasteRich(TEXT, null)).toBe(true);
      const first = surface.publishedLayout().pages.length;
      expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
      expect(measured.paragraphIds.length).toBeLessThan(PARAGRAPHS / 4);
      if (framed) {
        // The frame grows while the pages below wait, and they go on waiting.
        withFrame(surface, 30);
        expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
        expect(measured.paragraphIds.length).toBeLessThan(PARAGRAPHS / 2);
      }

      await settled(container);
      expect(surface.publishedLayout().pages.length).toBeGreaterThan(first + 8);
      const { paragraphIds } = measured;
      const again = paragraphIds.filter((id) => id !== paragraphId);
      expect(new Set(again).size).toBe(again.length);
      expect(again.length).toBeLessThanOrEqual(PARAGRAPHS);
    } finally {
      measured.dispose();
    }
    restore();
    const cold = mount(surface.session.save());
    if (framed) {
      withFrame(cold.surface, 30);
      await settled(cold.container);
    }
    expect(linesOf(surface)).toEqual(linesOf(cold.surface));
  });

test('typing during the paste goes on from the pages that stand', async () => {
  const { surface, container } = mount(docx('<w:p><w:r><w:t>Start</w:t></w:r></w:p>'));
  const paragraphId = surface.session.paragraphIds()[0]!;
  const caret = { paragraphId, offset: 5 };
  surface.setSelection({ anchor: caret, head: caret });
  surface.pasteRich(TEXT, null);
  expect(container.hasAttribute('data-docx-layout-pending')).toBe(true);
  surface.type('konec');
  surface.undo();
  surface.setSelection({ anchor: caret, head: caret });
  surface.type('X');
  await settled(container);
  restore();
  const cold = mount(surface.session.save());
  expect(linesOf(surface)).toEqual(linesOf(cold.surface));
});
