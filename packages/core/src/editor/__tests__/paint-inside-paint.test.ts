// A paint that is asked for during a paint (`surface-paint-turn.ts`). An observer that lends
// painted elements reads the layout while the page is written, and typed text can wait then.

import './settled-layout-oracle-fixture.ts';
import { expect, test } from 'bun:test';
import { docx, p } from '../../automation/__tests__/support/protocol.ts';
import type { PaginatedSurface } from '../paginated-surface.ts';
import type { SurfacePaintObserver } from '../surface-paint-observer.ts';
import { checkPaintedText } from './painted-text-check.ts';
import { mountedForOracle, pendingWork } from './settled-layout-oracle-fixture.ts';

const paintedText = (container: HTMLElement): string =>
  container.querySelector('.docx-paragraph-fragment')?.textContent ?? '';

/** Type "a" at the end of "Tail", with one observer that acts during the paint of it. */
async function typeWith(
  observe: (surface: PaginatedSurface, once: (act: () => void) => void) => SurfacePaintObserver,
  after?: (surface: PaginatedSurface, error: unknown) => void
) {
  const work = pendingWork();
  const mounted = mountedForOracle(docx(p('Tail') + p('Next')));
  const { surface, container } = mounted;
  try {
    const paragraphId = surface
      .layout()
      .pages[0]!.fragments.flatMap((fragment) =>
        fragment.kind === 'paragraph' ? [fragment.paragraphId] : []
      )[0]!;
    const end = { paragraphId, offset: 4 };
    surface.setSelection({ anchor: end, head: end });
    while (work.count() > 0) await work.turn();
    let armed = false;
    const stop = surface.observePaint(
      observe(surface, (act) => {
        if (!armed) return;
        armed = false;
        act();
      })
    );
    armed = true;
    // Directly, as a paint inside the landing of waiting text can land no other text.
    try {
      surface.type('a');
    } catch (error) {
      if (!after) throw error;
      after(surface, error);
    }
    for (let turn = 0; work.count() > 0 && turn < 200; turn += 1) await work.turn();
    const result = { painted: paintedText(container), check: checkPaintedText(surface, container) };
    stop();
    return result;
  } finally {
    mounted.dispose();
    work.restore();
  }
}

test('text that lands while an observer reads the layout is on the page', async () => {
  const { painted, check } = await typeWith((surface, once) => ({
    beforePaint: () =>
      once(() => {
        surface.enqueueType('b');
        surface.layout();
      }),
    afterPaint() {},
  }));
  expect(painted).toBe('Tailab');
  expect(check).toEqual({ difference: null, lines: 2 });
});

test('a reader that a paint calls gets the layout of that paint', async () => {
  let same: boolean | undefined;
  await typeWith((surface, once) => ({
    beforePaint: () =>
      once(() => {
        const before = surface.publishedLayout();
        surface.enqueueType('b');
        same = surface.layout() === before;
      }),
    afterPaint() {},
  }));
  expect(same).toBe(true);
});

test('an edit from any place in a paint is on the page after it', async () => {
  for (const place of ['beforePaint', 'afterPaint'] as const) {
    const { painted, check } = await typeWith((surface, once) => ({
      beforePaint() {},
      afterPaint() {},
      [place]: () =>
        once(() => {
          surface.enqueueType('b');
          surface.flushPendingInput();
        }),
    }));
    expect([place, painted, check.difference]).toEqual([place, 'Tailab', null]);
  }
});

test('an observer that edits on every paint does not hold the page', async () => {
  let edits = 0;
  const { painted, check } = await typeWith((surface) => ({
    beforePaint() {},
    afterPaint() {
      if (edits >= 20) return;
      edits += 1;
      surface.type('x');
    },
  }));
  expect(edits).toBe(20);
  expect(painted.replaceAll('x', '')).toBe('Taila');
  expect(painted).toHaveLength(25);
  expect(check.difference).toBeNull();
});

test('a paint that an observer broke is owed until a paint has finished', async () => {
  const errors: unknown[] = [];
  const { painted, check } = await typeWith(
    (_, once) => ({
      beforePaint: () =>
        once(() => {
          throw new Error('broken observer');
        }),
      afterPaint() {},
    }),
    (surface, error) => {
      errors.push(error);
      surface.setSelection(surface.state().selection);
    }
  );
  expect(errors).toHaveLength(1);
  expect(painted).toBe('Taila');
  expect(check.difference).toBeNull();
});
