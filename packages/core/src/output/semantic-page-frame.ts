import type { PageView } from '../layout/flow/layout-reader.ts';
import type { PageRecord } from '../layout/semantic-records.ts';
import { isolatePageFromHost } from './page-host-isolation.ts';

interface FrameOptions {
  readonly scale: number;
  readonly ariaHidden: boolean;
}

// A frame inherits the host reset even when it has no visible content. Keep a
// detached template in each owning document, with no page data or child nodes.
const templates = new WeakMap<Document, HTMLElement>();

export function pageFrame(
  document: Document,
  view: PageView,
  options: FrameOptions,
  materialized: boolean
): HTMLElement {
  let template = templates.get(document);
  if (!template) {
    template = document.createElement('div');
    template.className = 'docx-page';
    template.style.position = 'absolute';
    isolatePageFromHost(template);
    templates.set(document, template);
  }
  const element = template.cloneNode(false) as HTMLElement;
  element.dataset.materialized = String(materialized);
  updatePageFrame(element, view, options);
  return element;
}

/**
 * A virtual page has only its sheet geometry and accessibility attributes.
 * Apply w:pgSz (CT_PageSz, ECMA-376 Part 1, 17.6.13) at the new scale without
 * rebuilding the sheet or reading rounded pixel values back from the browser.
 */
export function updatePageFrame(
  element: HTMLElement,
  view: PageView,
  options: FrameOptions,
  previous?: FrameOptions,
  was?: PageView
): void {
  const { scale, ariaHidden } = options;
  const { width, height } = view.record.box;
  const old = was?.record.box;
  const resized = previous?.scale !== scale;
  if (was?.index !== view.index) element.dataset.pageIndex = String(view.index);
  // Every sheet starts at the left edge. The surface centres sheets of mixed widths.
  if (!was) element.style.left = '0px';
  if (resized || was?.top !== view.top) element.style.top = `${view.top * scale}px`;
  if (resized || old?.width !== width) element.style.width = `${width * scale}px`;
  if (resized || old?.height !== height) element.style.height = `${height * scale}px`;
  if (ariaHidden === previous?.ariaHidden) return;
  if (ariaHidden) {
    element.setAttribute('aria-hidden', 'true');
    element.setAttribute('role', 'presentation');
  } else if (previous) {
    element.removeAttribute('aria-hidden');
    element.removeAttribute('role');
  }
}

/** Marks a sheet that shows new text for a moment in front of a sheet that keeps its own. */
const IN_FRONT = 'data-docx-in-front';

/** Makes a painted sheet one that covers `back` and that nobody takes for the sheet of its page. */
export function sheetInFront(element: HTMLElement, back: HTMLElement): HTMLElement {
  delete element.dataset.pageIndex;
  delete element.dataset.materialized;
  element.setAttribute(IN_FRONT, '');
  element.setAttribute('aria-hidden', 'true');
  element.setAttribute('contenteditable', 'false');
  // Sheets of mixed widths are centred after the paint.
  element.style.left = back.style.left;
  return element;
}

// With hundreds of overlapping w:tc (CT_Tc, ECMA-376 Part 1 §17.4.65)
// paint boxes, composing the page with the rest of the editor can take
// longer than laying out the edit. Count actual cells, never grid spans.
function denseTable(page: PageRecord): boolean {
  let cells = 0;
  for (const block of page.fragments) {
    if (block.kind !== 'table') continue;
    for (const row of block.rows) {
      cells += row.cells.length;
      if (cells >= 256) return true;
    }
  }
  return false;
}

/**
 * Allow the editor stylesheet to request separate layers while typing.
 * Limit the hint to a small viewport and normal sheet sizes at this zoom.
 * A retained page can lose the hint on scrolling, zooming or reflow.
 */
export function markDenseTablePages(
  visible: readonly { readonly record: PageRecord; readonly element: HTMLElement }[],
  scale: number
): void {
  for (const { record, element } of visible) {
    const area = record.box.width * record.box.height * scale * scale;
    element.toggleAttribute(
      'data-docx-dense-table',
      visible.length <= 4 && area <= 1_600_000 && denseTable(record)
    );
  }
}
