// The caret is followed after each paint. The browser lays the page out for a read of the scroller
// that comes after a write, so a letter whose caret stays in view must not cause one.
import { afterEach, expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { docx, paragraph } from './paginated-surface-fixtures.ts';

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0)) cleanup();
});

function mountInScroller(height: number) {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  /** The text of the pages at each read of the scroll offset. */
  const reads: string[] = [];
  let top = 0;
  Object.defineProperties(scroller, {
    clientHeight: { value: height },
    scrollHeight: { value: 1_000_000 },
    scrollTop: {
      get: () => {
        reads.push(container.querySelector('.docx-pages')?.textContent ?? '');
        return top;
      },
      set: (next: number) => void (top = next),
    },
  });
  const body = Array.from({ length: 60 }, (_, index) => paragraph(`line ${index}`)).join('');
  const opened = mountPaginatedSurface(container, docx(body), { scale: 1 });
  if (!opened.ok) throw new Error(opened.reason);
  cleanups.push(() => {
    opened.surface.destroy();
    scroller.remove();
  });
  return { surface: opened.surface, reads, top: () => top };
}

test('a letter whose caret stays in view reads the scroller only before it is painted', () => {
  const { surface, reads, top } = mountInScroller(600);
  const caret = { paragraphId: surface.session.paragraphIds()[2]!, offset: 6 };
  surface.setSelection({ anchor: caret, head: caret });
  surface.focus();
  surface.type('q');
  reads.length = 0;
  surface.type('z');
  expect(reads.filter((text) => text.includes('qz'))).toEqual([]);
  expect(reads.length).toBeGreaterThan(0);
  expect(top()).toBe(0);
});

test('a letter whose caret is out of view still brings it into view', () => {
  const { surface, top } = mountInScroller(600);
  const caret = { paragraphId: surface.session.paragraphIds()[59]!, offset: 7 };
  surface.setSelection({ anchor: caret, head: caret });
  surface.focus();
  const scroller = document.querySelector('.docx-editor__scroll-container')!;
  scroller.scrollTop = 0;
  surface.type('z');
  expect(top()).toBeGreaterThan(0);
});
