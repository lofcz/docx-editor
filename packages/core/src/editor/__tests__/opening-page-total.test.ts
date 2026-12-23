import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { createDocxEditor } from '../docx-editor.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { continueProgressiveOpen, progressiveOpenPending } from '../surface-progressive-open.ts';
import { docx, paragraph } from './paginated-surface-fixtures.ts';

// A page counter shows no total while the document opens, and the right one from its end on.

test('the total is no total until the last page is laid out', () => {
  const lines = Array.from({ length: 600 }, (_, at) => paragraph(`${at} ${'of it '.repeat(60)}`));
  const mounted = mountPaginatedSurface(document.createElement('div'), docx(lines.join('')), {
    progressiveOpen: true,
  } as Parameters<typeof mountPaginatedSurface>[2]);
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const partial: number[] = [];
  while (progressiveOpenPending(surface)) {
    const { hasAllPages, pageCount } = surface.state();
    expect(hasAllPages).toBe(false);
    partial.push(pageCount);
    continueProgressiveOpen(surface, 0);
  }
  const pages = surface.layout().pages.length;
  expect(Math.min(...partial)).toBeLessThan(pages);
  expect(surface.state()).toMatchObject({ hasAllPages: true, pageCount: pages });
  // Pages that an edit leaves to a later task make no partial total of it.
  const at = { paragraphId: surface.session.paragraphIds()[300]!, offset: 0 };
  surface.setSelection({ anchor: at, head: at });
  surface.type('x');
  expect(surface.state().hasAllPages).toBe(true);
  surface.destroy();
});

test('a document that opens at once has its total at once', () => {
  const editor = createDocxEditor({ document: docx(paragraph('Short')) });
  expect(editor.snapshot().page.complete).toBe(false);
  editor.attach(document.createElement('div'));
  expect(editor.snapshot().page).toMatchObject({ total: 1, complete: true });
  editor.destroy();
});
