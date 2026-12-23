// Every sheet shows the page that the layout has now, also a sheet whose page changed while it was
// empty paper outside the view.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { hitTestSheet } from '../../layout/semantic-hit-test.ts';
import { waitingPagesOf } from '../../output/semantic-paint-retained.ts';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { continueProgressiveOpen, progressiveOpenPending } from '../surface-progressive-open.ts';
import { docx } from './paginated-surface-fixtures.ts';
import { checkPaintedText } from './painted-text-check.ts';

const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const table = (at: number) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid><w:tr>' +
  `<w:tc><w:tcPr/>${p(`Buňka ${at}`)}</w:tc><w:tc><w:tcPr/>${p(`Vedle ${at}`)}</w:tc></w:tr></w:tbl>`;
const body = Array.from({ length: 600 }, (_, at) =>
  at % 40 === 20 ? table(at) + p(`Pod tabulkou ${at}`) : p(`Odstavec ${at}`)
).join('');

const HEIGHT = 700;
const frame = (): Promise<void> => new Promise((done) => setTimeout(done, 20));

function open() {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperty(scroller, 'clientHeight', { value: HEIGHT });
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  const mounted = mountPaginatedSurface(container, docx(body), {
    scale: 1,
    progressiveOpen: true,
  } as Parameters<typeof mountPaginatedSurface>[2]);
  if (!mounted.ok) throw new Error(mounted.reason);
  const { surface } = mounted;
  const px = (element: HTMLElement) => parseFloat(element.style.top);
  /** Looks at each screen of the document and answers the paragraphs that were drawn. */
  const readThrough = async (): Promise<ReadonlySet<string>> => {
    const seen = new Set<string>();
    const pages = container.querySelector<HTMLElement>('.docx-pages')!;
    for (let top = 0; top < parseFloat(pages.style.height); top += HEIGHT / 2) {
      scroller.scrollTop = top;
      scroller.dispatchEvent(new Event('scroll'));
      await frame();
      const layout = surface.publishedLayout();
      const check = checkPaintedText(surface, container, layout);
      expect(check.difference).toBe(null);
      expect(check.lines).toBeGreaterThan(0);
      // The check above makes sure that a sheet which still waits is out of view.
      const waiting = waitingPagesOf(pages);
      for (const content of pages.querySelectorAll<HTMLElement>('.docx-page-content')) {
        if (waiting.has(Number(content.parentElement!.dataset.pageIndex))) continue;
        for (const drawn of content.children as Iterable<HTMLElement>) {
          const { paragraphId } = drawn.dataset;
          if (!paragraphId) continue;
          // A press on the drawn paragraph lands in it.
          const y = px(content.parentElement!) + px(content) + px(drawn) + 2;
          const x = parseFloat(content.style.left) + 2;
          expect(hitTestSheet(layout, { x, y })?.position.paragraphId).toBe(paragraphId);
        }
      }
      for (const drawn of pages.querySelectorAll<HTMLElement>('.docx-paragraph-fragment'))
        seen.add(drawn.dataset.paragraphId!);
    }
    return seen;
  };
  const close = () => {
    surface.destroy();
    scroller.remove();
  };
  return { surface, readThrough, close };
}

test('a document that opens in stages draws every paragraph where the layout has it', async () => {
  const { surface, readThrough, close } = open();
  try {
    let stages = 0;
    for (; progressiveOpenPending(surface); stages += 1) {
      continueProgressiveOpen(surface, 1);
      await frame();
      expect(stages).toBeLessThan(500);
    }
    expect(stages).toBeGreaterThan(0);
    const ids = surface.session.paragraphIds();
    // The host gives its widgets room. The view shows the first page, the rest is empty paper.
    surface.setBlockInsets(new Map([[ids[3]!, { left: 0, right: 0, top: 90, bottom: 40 }]]));
    await frame();
    expect(await readThrough()).toEqual(new Set(ids));
    // The same with the paper already in the DOM, and pages that lose text.
    surface.setBlockInsets(new Map([[ids[3]!, { left: 0, right: 0, top: 10, bottom: 0 }]]));
    expect(await readThrough()).toEqual(new Set(ids));
  } finally {
    close();
  }
});
