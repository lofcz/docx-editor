import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { continueProgressiveOpen, progressiveOpenPending } from '../surface-progressive-open.ts';
import { docx, paragraph } from './paginated-surface-fixtures.ts';

// A host learns the height of a card once it is drawn, often while the later pages still open.

const FIRST_CUT = 64;
const BLOCKS = 600;
const bytes = docx(
  Array.from({ length: BLOCKS }, (_, at) => paragraph(`${at} ${'of it '.repeat(60)}`)).join('')
);

function open(progressiveOpen: boolean) {
  const mounted = mountPaginatedSurface(document.createElement('div'), bytes, {
    progressiveOpen,
  } as Parameters<typeof mountPaginatedSurface>[2]);
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const room = () =>
    surface.setBlockInsets(
      new Map([[surface.session.paragraphIds()[1]!, { left: 0, right: 0, bottom: 150 }]])
    );
  /** The place of every line, by its text. */
  const places = () =>
    surface
      .layout()
      .pages.flatMap(({ fragments }, page) =>
        fragments.flatMap((fragment) =>
          fragment.kind === 'paragraph'
            ? fragment.lines.map(({ box, range }) => [page, box.y, range.start, range.end])
            : []
        )
      );
  const laidOut = () =>
    new Set(
      surface
        .layout()
        .pages.flatMap(({ fragments }) =>
          fragments.map((fragment) => (fragment.kind === 'paragraph' ? fragment.paragraphId : ''))
        )
    ).size;
  return { surface, room, places, laidOut };
}

test('room for a block during the opening is made by the pass for the later pages', () => {
  const [opening, whole] = [open(true), open(false)];
  const { surface } = opening;
  // The pass beyond the first cut has started, and most pages are still to come.
  for (let step = 0; step < 40 && progressiveOpenPending(surface); step += 1)
    continueProgressiveOpen(surface, 0);
  expect(progressiveOpenPending(surface)).toBe(true);
  expect(opening.laidOut()).toBeLessThan(BLOCKS / 2);
  opening.room();
  surface.flushPendingInput();
  expect(opening.laidOut()).toBeGreaterThan(FIRST_CUT);
  expect(progressiveOpenPending(surface)).toBe(true);
  while (!continueProgressiveOpen(surface, 1000));

  whole.room();
  whole.surface.flushPendingInput();
  expect(opening.places()).toEqual(whole.places());
  surface.destroy();
  whole.surface.destroy();
});
