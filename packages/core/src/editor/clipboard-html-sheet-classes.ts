// The formatting of cells copied from a spreadsheet.
//
// Excel writes what a person set on a cell as a class: `.xl65 { font-weight:700; background:yellow }`
// with `class=xl65` on the `td`, and `.font5` on a part of the text in it. Only the size of the
// cell is inline. The rule of `td` holds the defaults of the sheet, which the document replaces
// with its own.

import { readStyleRules } from './clipboard-html-styles.ts';

const SHEET_CLASS = /^\.((?:xl|font)\d{1,6})$/;
const MAX_STYLE_ELEMENTS = 16;

/**
 * Writes the class rules of a spreadsheet into the `style` of the elements that carry the class,
 * before what stands there already: an inline declaration wins. `doc` is the detached parse of the
 * clipboard, and this runs before anything reads it.
 */
export function inlineSheetClasses(doc: Document): void {
  const styles = doc.getElementsByTagName('style');
  if (styles.length === 0 || styles.length > MAX_STYLE_ELEMENTS) return;
  const rules = new Map<string, string>();
  for (const style of Array.from(styles)) {
    const read = readStyleRules(style.textContent ?? '', (selector, block) => {
      for (const one of selector.split(',')) {
        const name = SHEET_CLASS.exec(one.trim())?.[1];
        if (name) rules.set(name, `${rules.get(name) ?? ''}${block.trim().replace(/;?$/, ';')}`);
      }
    });
    if (!read) return;
  }
  if (rules.size === 0) return;
  for (const element of Array.from(doc.querySelectorAll('[class]'))) {
    const own = Array.from(element.classList, (name) => rules.get(name) ?? '').join('');
    if (own) element.setAttribute('style', own + (element.getAttribute('style') ?? ''));
  }
}
