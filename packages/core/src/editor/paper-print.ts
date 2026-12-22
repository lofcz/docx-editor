// The paper pages in a frame of their own: for the browser's print dialog, and as one HTML
// document with its fonts and pictures for a service that renders a PDF.

import { cmapMapsCodePoint, unicodeCmapSubtable } from '../layout/sfnt-cmap-coverage.ts';
import type { PaintedFontFace } from './embedded-font-faces.ts';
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

/** Run `use` with a hidden, empty document that holds the sheets of `pages`. */
async function withSheets<T>(
  pages: PaperPages,
  { container = globalThis.document.body, title, signal }: PaperPrintOptions,
  use: (frame: Window, sheets: Document) => Promise<T>
): Promise<T> {
  const frame = container.ownerDocument.createElement('iframe');
  frame.setAttribute('aria-hidden', 'true');
  frame.setAttribute('tabindex', '-1');
  frame.setAttribute('data-docx-print-frame', '');
  // A frame without a layout box does not print.
  frame.style.cssText =
    'position:fixed;right:0;bottom:0;width:1px;height:1px;border:0;opacity:0;pointer-events:none;';
  // An empty frame would be in quirks mode, where lines get other heights.
  frame.srcdoc = '<!doctype html><html><head><meta charset="utf-8"></head><body></body></html>';
  const loaded = new Promise<void>((resolve) =>
    frame.addEventListener('load', () => resolve(), { once: true })
  );
  container.append(frame);
  try {
    await loaded;
    const document = frame.contentDocument!;
    if (title) document.title = title;
    const sheets = await pages.sheetsIn(document, signal);
    try {
      signal?.throwIfAborted();
      return await use(frame.contentWindow!, document);
    } finally {
      sheets.dispose();
    }
  } finally {
    frame.remove();
  }
}

/**
 * Print `pages`. The sheets are built in a hidden frame of their own, so no style, control or
 * mark of the application can reach the paper. Resolves when the print dialog has closed.
 * @public
 */
export function printPaperPages(pages: PaperPages, options: PaperPrintOptions = {}): Promise<void> {
  return withSheets(pages, options, async (target) => {
    const owner = target.frameElement!.ownerDocument;
    const focused = owner.activeElement as HTMLElement | null;
    const closed = new Promise<void>((resolve) =>
      target.addEventListener('afterprint', () => resolve(), { once: true })
    );
    target.focus();
    target.print();
    await closed;
    if (focused?.isConnected) focused.focus({ preventScroll: true });
  });
}

/** A font or picture of {@link PaperMarkup}. @public */
export interface PaperResource {
  readonly id: string;
  readonly mime: string;
  readonly bytes: Uint8Array;
}

/** The sheets as one HTML document. It loads nothing but its resources. @public */
export interface PaperMarkup {
  readonly html: string;
  readonly resources: readonly PaperResource[];
}

/**
 * The sheets of `pages` as markup for a browser elsewhere, such as a PDF service. `reference`
 * gives the address under which that browser finds the resource `id` (`r1`, `r2`, …).
 * Only the faces that the text needs are resources.
 * @public
 */
export function paperMarkup(
  pages: PaperPages,
  reference: (id: string) => string,
  options: PaperPrintOptions = {}
): Promise<PaperMarkup> {
  return withSheets(pages, options, async (_target, document) => {
    const resources: PaperResource[] = [];
    const add = (mime: string, bytes: Uint8Array): string => {
      const id = `r${resources.length + 1}`;
      resources.push({ id, mime, bytes });
      return reference(id);
    };
    const faces = facesOf(document, pages.faces()).map(
      ({ family, weight, style, unicodeRange, bytes }) =>
        `@font-face { font-family: "${family}"; font-weight: ${weight}; font-style: ${style};` +
        `${unicodeRange ? ` unicode-range: ${unicodeRange};` : ''} src: url("${add(
          bytes[0] === 0x4f ? 'font/otf' : 'font/ttf',
          bytes
        )}"); }`
    );
    const pictures = new Map<string, string>();
    for (const image of document.querySelectorAll<HTMLImageElement>('img[src^="blob:"]')) {
      const source = image.getAttribute('src')!;
      let placed = pictures.get(source);
      if (!placed) {
        const blob = await (await fetch(source)).blob();
        placed = add(blob.type, new Uint8Array(await blob.arrayBuffer()));
        pictures.set(source, placed);
      }
      image.setAttribute('src', placed);
    }
    const style = document.createElement('style');
    // SAFE: engine-minted family aliases, descriptors, and the addresses of `reference`.
    style.textContent = faces.join('\n');
    document.head.append(style);
    return { html: `<!doctype html>${document.documentElement.outerHTML}`, resources };
  });
}

/** The faces that draw the text of `document`, as CSS font matching picks them. */
function facesOf(
  document: Document,
  registered: readonly PaintedFontFace[]
): readonly PaintedFontFace[] {
  const byFamily = new Map<string, PaintedFontFace[]>();
  for (const face of registered) {
    // A placeholder holds the slot of a missing face and draws nothing.
    if (face.unicodeRange === 'U+10FFFF') continue;
    const faces = byFamily.get(face.family);
    if (faces) faces.push(face);
    else byFamily.set(face.family, [face]);
  }
  const view = document.defaultView!;
  /** The characters of each font stack, weight and style. */
  const texts = new Map<string, { style: CSSStyleDeclaration; characters: Set<number> }>();
  const walker = document.createTreeWalker(document.body, view.NodeFilter.SHOW_TEXT);
  while (walker.nextNode()) {
    const style = view.getComputedStyle(walker.currentNode.parentElement!);
    const key = `${style.fontFamily}|${style.fontWeight}|${style.fontStyle}`;
    let text = texts.get(key);
    if (!text) texts.set(key, (text = { style, characters: new Set() }));
    for (const character of walker.currentNode.nodeValue!)
      text.characters.add(character.codePointAt(0)!);
  }
  const used = new Set<PaintedFontFace>();
  for (const { style, characters } of texts.values()) {
    let open = [...characters];
    for (const name of style.fontFamily.split(',')) {
      const faces = byFamily.get(name.trim().replace(/^["']|["']$/g, ''));
      if (!faces || open.length === 0) continue;
      const face = nearestFace(faces, Number(style.fontWeight), style.fontStyle !== 'normal');
      const table = unicodeCmapSubtable(face.bytes, 0);
      if (!table) continue;
      const rest = open.filter((character) => !cmapMapsCodePoint(face.bytes, table, character));
      if (rest.length < open.length) used.add(face);
      open = rest;
    }
  }
  return [...used];
}

/** CSS Fonts Level 4, font matching: the style first, then the nearest weight. */
function nearestFace(
  faces: readonly PaintedFontFace[],
  weight: number,
  italic: boolean
): PaintedFontFace {
  const styled = faces.filter((face) => (face.style === 'italic') === italic);
  const distance = (face: PaintedFontFace) => {
    const own = Number(face.weight);
    const wrongSide = weight >= 500 ? own < weight : own > weight;
    return Math.abs(own - weight) + (wrongSide ? 1000 : 0);
  };
  return [...(styled.length ? styled : faces)].sort((a, b) => distance(a) - distance(b))[0]!;
}
