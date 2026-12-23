// The prefixes a large open lays out are sized by content, so every machine lays out the same
// prefixes and publishes the same pagination.

import { describe, expect, test } from 'bun:test';
import { continueOpeningLayout } from '../docx-editor-opening-layout.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import {
  bodyBlockWeight,
  completeProgressiveOpen,
  nextPrefixLimit,
  progressiveOpenWait,
} from '../surface-progressive-open.ts';
import { docx, paragraph as bodyParagraph } from './paginated-surface-fixtures.ts';

const text = (value: string) => ({ kind: 'textValue', value });
const paragraph = (length: number) => ({ kind: 'paragraph', children: [text('x'.repeat(length))] });

describe('nextPrefixLimit', () => {
  test('a step holds a fixed amount of text, at least a few blocks', () => {
    const blocks = Array.from({ length: 10_000 }, () => paragraph(1_000));
    const first = nextPrefixLimit(0, blocks.length, (index) => blocks[index]);
    expect(first).toBe(60);
    expect(nextPrefixLimit(first, blocks.length, (index) => blocks[index])).toBe(120);
    const short = Array.from({ length: 100 }, () => paragraph(1));
    expect(nextPrefixLimit(0, short.length, (index) => short[index])).toBe(100);
  });

  test('heavy blocks still advance by the minimum step, light ones by the maximum', () => {
    const heavy = Array.from({ length: 100 }, () => paragraph(500_000));
    expect(nextPrefixLimit(10, heavy.length, (index) => heavy[index])).toBe(26);
    const light = Array.from({ length: 20_000 }, () => paragraph(0));
    expect(nextPrefixLimit(0, light.length, (index) => light[index])).toBe(4096);
  });

  test('the weight of a block is its text, counted once per block', () => {
    const block = { kind: 'table', children: [paragraph(10), paragraph(20)] };
    expect(bodyBlockWeight(block)).toBe(31);
    expect(bodyBlockWeight(block)).toBe(31);
  });
});

describe('painting a longer document during input', () => {
  test('a queued layout step lets this editor paint toolbar and keyboard feedback first', async () => {
    const root = document.createElement('div');
    root.className = 'docx-editor';
    const button = document.createElement('button');
    const container = document.createElement('div');
    root.append(button, container);
    document.body.append(root);
    try {
      const mounted = mountPaginatedSurface(container, docx(bodyParagraph('A').repeat(96)), {
        progressiveOpen: true,
      } as Parameters<typeof mountPaginatedSurface>[2]);
      if (!mounted.ok) throw new Error(mounted.reason);
      const { surface } = mounted;
      try {
        const tasks: Array<() => void> = [];
        const view = {
          scheduler: {
            postTask(run: () => void) {
              tasks.push(run);
              return Promise.resolve();
            },
          },
        } as unknown as Window;
        let steps = 0;
        continueOpeningLayout(surface, {
          current: () => surface,
          view: () => view,
          slice: (run) => {
            steps++;
            return run();
          },
          settled() {},
        });
        document.body.click();
        expect(progressiveOpenWait(surface)).toBeNull();
        button.click();
        const frame = progressiveOpenWait(surface);
        expect(frame).not.toBeNull();
        tasks.shift()!();
        expect(steps).toBe(0);
        expect(tasks).toHaveLength(0);
        await frame;
        expect(tasks).toHaveLength(1);
        expect(progressiveOpenWait(surface)).toBeNull();
        const pages = container.querySelector('.docx-pages')!;
        const move = (buttons: number) =>
          void pages.dispatchEvent(new PointerEvent('pointermove', { bubbles: true, buttons }));
        move(0);
        expect(progressiveOpenWait(surface)).toBeNull();
        // A drag that extends the selection paints first, too.
        move(1);
        const dragFrame = progressiveOpenWait(surface);
        expect(dragFrame).not.toBeNull();
        await dragFrame;
        expect(progressiveOpenWait(surface)).toBeNull();
        pages.dispatchEvent(new KeyboardEvent('keydown', { key: 'a', bubbles: true }));
        const keyFrame = progressiveOpenWait(surface);
        expect(keyFrame).not.toBeNull();
        expect(completeProgressiveOpen(surface)).toBe(true);
        tasks.shift()!();
        expect(steps).toBe(0);
        await keyFrame;
        expect(tasks).toHaveLength(0);
      } finally {
        surface.destroy();
      }
    } finally {
      root.remove();
    }
  });

  for (const viewport of [false, true]) {
    test(`text typed during an opening stands before the last page does (viewport: ${viewport})`, () => {
      const container = document.createElement('div');
      if (viewport) {
        const scroller = document.createElement('div');
        scroller.className = 'docx-editor__scroll-container';
        Object.defineProperty(scroller, 'clientHeight', { value: 800 });
        scroller.append(container);
      }
      const bytes = docx(
        bodyParagraph('A paragraph').repeat(95) + bodyParagraph('Final paragraph')
      );
      const mounted = mountPaginatedSurface(container, bytes, {
        progressiveOpen: true,
      } as Parameters<typeof mountPaginatedSurface>[2]);
      if (!mounted.ok) throw new Error(mounted.reason);
      const { surface } = mounted;
      try {
        const pages = container.querySelector('.docx-pages')!;
        const type = (data: string) => {
          pages.dispatchEvent(
            new InputEvent('beforeinput', {
              bubbles: true,
              cancelable: true,
              inputType: 'insertText',
              data,
            })
          );
          surface.flushPendingInput();
        };
        type('a');
        expect(progressiveOpenWait(surface)).toBeNull();
        type('b');
        // A synchronous reader can still finish opening immediately.
        expect(completeProgressiveOpen(surface)).toBe(true);
        expect(surface.session.storyText({ kind: 'body' })?.startsWith('abA paragraph')).toBe(true);
        if (!viewport) expect(pages.textContent).toContain('Final paragraph');
        expect(progressiveOpenWait(surface)).toBeNull();
      } finally {
        surface.destroy();
      }
    });
  }
});
