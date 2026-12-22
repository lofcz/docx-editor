// Printing the paper pages from the browser's own print dialog.

import type { PaperPages } from './paper-pages.ts';

/** @public */
export interface PaperPrintOptions {
  /** The document title: the dialog offers it as the name of a PDF. */
  readonly title?: string;
  /**
   * Receives the hidden print frame. For an editor inside a modal dialog, pass an element inside
   * that dialog: the rest of the page is inert there. Default: the body of the page.
   */
  readonly container?: Element;
  readonly signal?: AbortSignal;
}

/**
 * Print `pages`. The sheets are built in a hidden frame of their own, so no style, control or
 * mark of the application can reach the paper. Resolves when the print dialog has closed.
 * @public
 */
export async function printPaperPages(
  pages: PaperPages,
  options: PaperPrintOptions = {}
): Promise<void> {
  const container = options.container ?? globalThis.document.body;
  const frame = container.ownerDocument.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  frame.setAttribute('tabindex', '-1');
  frame.setAttribute('data-docx-print-frame', '');
  // A frame without a layout box does not print.
  frame.style.cssText =
    'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none;';
  // An empty frame would be in quirks mode, where lines get other heights.
  frame.srcdoc = '<!doctype html><html><head></head><body></body></html>';
  const loaded = new Promise<void>((resolve) =>
    frame.addEventListener('load', () => resolve(), { once: true })
  );
  container.append(frame);
  try {
    await loaded;
    const target = frame.contentWindow!;
    const document = frame.contentDocument!;
    if (options.title) document.title = options.title;
    await pages.sheetsIn(document, options.signal);
    options.signal?.throwIfAborted();
    const focused = container.ownerDocument.activeElement as HTMLElement | null;
    const closed = new Promise<void>((resolve) =>
      target.addEventListener('afterprint', () => resolve(), { once: true })
    );
    target.focus();
    target.print();
    await closed;
    if (focused?.isConnected) focused.focus({ preventScroll: true });
  } finally {
    frame.remove();
  }
}
