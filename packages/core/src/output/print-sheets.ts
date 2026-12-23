// The sheets a printer gets: painted pages in document flow, one per physical page.
//
// The painter places pages for a screen: each sheet at its offset on one tall canvas, every run
// with its own inline style, every node bound to the editing model. Paper needs none of that. A
// print document wants one block per page, a page box of the same size (`w:pgSz`, CT_PageSz,
// ECMA-376 Part 1, 17.6.13), and as little markup as possible: the browser resolves the style of
// every node before it can print, and a rendering service has to receive all of it. So the inline
// styles become shared classes here, and the editing attributes go.

import { sheetPage } from '../layout/flow/view/page-place.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
import type { PageRecord, SemanticLayout } from '../layout/semantic-records.ts';
import { PAINTED_TEXT_CSS } from './painted-text-sheet.ts';
import { paintSemanticLayoutWithAuthorSlots, type PaintOptions } from './semantic-paint.ts';

/** CSS pixels for one point at full size. */
const SCALE = 96 / 72;

/**
 * Rules the painted pages expect from the editor stylesheet, for what shows on paper. The print
 * document loads nothing else.
 */
const PAGE_CSS = `
html, body { margin: 0; padding: 0; background: #fff; }
* { -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.docx-page { background: #fff; overflow: clip; break-after: page; break-inside: avoid; }
.docx-page:last-child { break-after: auto; }
.docx-drawing-layer { position: absolute; inset: 0; }
.docx-drawing-layer-behind { z-index: 0; }
.docx-drawing-layer-front { z-index: 2; }
.docx-page > .docx-drawing-layer-front[data-docx-hf-front] { z-index: 0; }
.docx-page > .docx-page-borders[data-docx-z-order='front'] { z-index: 2; }
.docx-drawing-image-frame { width: 100%; height: 100%; }
.docx-drawing-crop-viewport { position: relative; }
.docx-drawing-image { position: absolute; max-width: none; max-height: none; image-orientation: from-image; }
.docx-drawing--revision-deletion { opacity: 0.6; }
.docx-tab { display: inline-block; min-width: 2em; white-space: pre; }
.docx-drawing-placeholder-card { display: none; }
[data-docx-form-checkbox] { position: relative; -webkit-text-fill-color: transparent; }
[data-docx-form-checkbox]::before { content: ''; position: absolute; top: 50%; left: 50%; box-sizing: border-box;
  width: 1em; height: 1em; transform: translate(-50%, -50%); border: 0.0625em solid currentcolor; z-index: 1; }
[data-docx-form-checkbox][data-checked='true']::after { content: ''; position: absolute; top: 50%; left: 50%; z-index: 1;
  width: 1em; height: 1em; transform: translate(-50%, -50%);
  background: linear-gradient(to top right, transparent 44%, currentcolor 46%, currentcolor 54%, transparent 56%),
    linear-gradient(to top left, transparent 44%, currentcolor 46%, currentcolor 54%, transparent 56%); }
`;

/** Attributes that bind painted nodes to the editing model. Paper has no model. */
const EDITING_ATTRIBUTE = /^(?:contenteditable|tabindex|spellcheck|draggable|data-.*)$/;
/** The data attributes that the rules above, or the painted text rules, select. */
const STYLED_ATTRIBUTE =
  /^data-docx-(?:marker|marker-text|scaled|customized|hf-front|z-order|form-checkbox)$|^data-checked$/;

/** Consecutive pages: the position of the first one, from 0, and how many. */
export interface SheetRange {
  readonly from: number;
  readonly count: number;
}

export interface PrintSheetsOptions {
  /** The pages to paint. All of them when absent. */
  readonly range?: SheetRange;
  readonly paint?: PaintOptions;
  readonly authorSlots?: ReadonlyMap<string, number>;
  /** The value of a custom property on the screen, such as the colour of a tracked change. */
  readonly variable?: (name: string) => string;
  /** Asked between groups of pages, so a long document does not hold the main thread. */
  readonly pause?: () => Promise<void> | null;
  /** Ends the work; the sheets built so far stay for `dispose`. */
  readonly cancelled?: () => boolean;
}

export interface PrintSheets {
  /** The painted sheets, one element per page, in `root`. */
  readonly pages: readonly HTMLElement[];
  /** The style element of the sheets, in the head of the document of `root`. */
  readonly style: HTMLStyleElement;
  /** Removes the sheets, their styles and the object URLs of their pictures. */
  dispose(): void;
}

/**
 * Paint the pages of `layout`, or those of `range`, as sheets into `root`, an empty element of a
 * document that prints nothing else.
 */
export async function paintPrintSheets(
  root: HTMLElement,
  layout: SemanticLayout,
  {
    range,
    paint = {},
    authorSlots,
    variable = () => '',
    pause = () => null,
    cancelled = () => false,
  }: PrintSheetsOptions = {}
): Promise<PrintSheets> {
  const document = root.ownerDocument;
  const style = document.createElement('style');
  const classes = createStyleClasses();
  const sizes = new Map<string, string>();
  // One address per picture, however many groups of pages show it.
  const port = paint.imageUrlPort;
  const addresses = new Map<string, string>();
  const dispose = () => {
    for (const address of addresses.values()) port?.revoke(address);
    addresses.clear();
    root.replaceChildren();
    style.remove();
  };
  const options: PaintOptions = {
    ...paint,
    scale: SCALE,
    ariaHidden: false,
    fieldShading: 'never',
    shadeFormFields: false,
    showParagraphMarks: false,
    paper: true,
    ...(port
      ? {
          imageUrlPort: {
            create(handle, mime) {
              let address = addresses.get(handle.resourceKey);
              if (!address)
                addresses.set(handle.resourceKey, (address = port.create(handle, mime)));
              return address;
            },
            // The pages stay until `dispose`.
            revoke: () => undefined,
          },
        }
      : {}),
  };
  const pages: HTMLElement[] = [];
  const sheets = pagesOf(layout);
  const first = Math.max(0, range?.from ?? 0);
  const end = Math.min(sheets.count, range ? range.from + range.count : sheets.count);
  // The painter looks at every page it was given, and the browser lays out what it shows. So each
  // group of pages is painted by itself, and the root shows only when all of them are there.
  root.style.display = 'none';
  for (let at = first; at < end && !cancelled(); at += PAGES_PER_STEP) {
    const records: PageRecord[] = [];
    for (let index = at; index < Math.min(end, at + PAGES_PER_STEP); index += 1) {
      const sheet = sheets.page(index);
      if (sheet) records.push(sheetPage(sheet));
    }
    const group = document.createElement('div');
    root.append(group);
    paintSemanticLayoutWithAuthorSlots(
      group,
      { ...layout, pages: records },
      { ...options, materialize: new Set(records.keys()) },
      authorSlots,
      'text'
    );
    const elements = [...group.children] as HTMLElement[];
    for (const [index, element] of elements.entries()) {
      const { width, height } = records[index]!.box;
      const key = `${points(width)} ${points(height)}`;
      let name = sizes.get(key);
      if (!name) sizes.set(key, (name = `docx-sheet-${sizes.size + 1}`));
      element.style.position = 'relative';
      element.style.left = element.style.top = 'auto';
      // A sheet a hair taller than its page box starts another page.
      element.style.height = `${height * SCALE - 0.05}px`;
      element.style.setProperty('page', name);
      simplify(element, classes);
    }
    pages.push(...elements);
    group.replaceWith(...elements);
    const wait = pause();
    if (wait) await wait;
  }
  const pageRules = [...sizes].map(([size, name]) => `@page ${name} { size: ${size}; margin: 0; }`);
  // SAFE: engine constants, lengths, custom properties of the page around the editor, and
  // declarations the browser already parsed from the painter's own inline styles. No document
  // text reaches the sheet.
  const css = [PAGE_CSS, PAINTED_TEXT_CSS, ...pageRules, classes.css()].join('\n');
  const used = new Set([...css.matchAll(/var\((--doc-[\w-]+)/g)].map((match) => match[1]!));
  const values = [...used].flatMap((name) => {
    const value = variable(name).trim();
    return value ? [`${name}: ${value};`] : [];
  });
  style.textContent = `:root { ${values.join(' ')} }\n${css}`;
  document.head.append(style);
  root.style.removeProperty('display');
  if (!root.getAttribute('style')) root.removeAttribute('style');
  return { pages, style, dispose };
}

const PAGES_PER_STEP = 4;
const points = (value: number): string => `${Math.round(value * 100) / 100}pt`;

interface StyleClasses {
  classFor(declarations: string): string;
  css(): string;
}

/** One class per distinct inline style. */
function createStyleClasses(): StyleClasses {
  const names = new Map<string, string>();
  return {
    classFor(declarations) {
      let name = names.get(declarations);
      if (!name) names.set(declarations, (name = `s${names.size.toString(36)}`));
      return name;
    },
    // Inline style beat every rule, the painted text rules with their two ids included. Three
    // ids that no element has keep that order for the class. The class stays outside `:not()`, so
    // the browser finds the rules of an element by its class instead of trying all of them.
    css: () =>
      [...names]
        .map(
          ([declarations, name]) =>
            `.${name}:not(#docx-print#docx-print#docx-print) { ${declarations} }`
        )
        .join('\n'),
  };
}

function simplify(page: HTMLElement, classes: StyleClasses): void {
  for (const element of [page, ...page.querySelectorAll('*')]) {
    for (const { name } of [...element.attributes])
      if (EDITING_ATTRIBUTE.test(name) && !STYLED_ATTRIBUTE.test(name))
        element.removeAttribute(name);
    const declarations = element.getAttribute('style');
    if (declarations === null) continue;
    element.removeAttribute('style');
    if (declarations) element.classList.add(classes.classFor(declarations));
  }
}
