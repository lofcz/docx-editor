// Where a content control sits: around blocks, inline content, table rows, or table cells.

import { contentControlContentNodeOf } from './content-control-nodes.ts';
import { isOmmlEquationAtom } from './omml-display.ts';
import { isInlineRunContainer } from './ooxml-shared.ts';
import type { OoxmlNode } from './ooxml-tree.ts';

/** Where a control sits, read off what its content holds. */
export type ContentControlLevel = 'block' | 'inline' | 'row' | 'cell' | 'empty';

/**
 * How deeply a control is nested inside other controls.
 *
 * Bounded by {@link MAX_CONTENT_CONTROL_NESTING}: nesting depth comes from a file and is a
 * recursion bound.
 */
export function contentControlLevelOf(control: OoxmlNode): ContentControlLevel {
  const content = contentControlContentNodeOf(control);
  if (!content) return 'empty';
  let sawInline = false;
  for (const child of content.children) {
    if (child.kind === 'textValue') continue;
    if (child.kind === 'tableRow') return 'row';
    if (child.kind === 'tableCell') return 'cell';
    if (child.kind === 'paragraph' || child.kind === 'table') return 'block';
    if (child.kind === 'contentControl') {
      const nested = contentControlLevelOf(child);
      if (nested !== 'empty') return nested;
      continue;
    }
    if (
      child.kind === 'run' ||
      child.kind === 'fldSimple' ||
      isInlineRunContainer(child) ||
      isOmmlEquationAtom(child)
    ) {
      sawInline = true;
      continue;
    }
    // A generic child (a drawing, an `mc:AlternateContent`) says nothing about the level
    // by itself; the level comes from the typed content beside it, if any.
  }
  if (sawInline) return 'inline';
  // A `w:sdt` whose content holds only generic children is a control the reader could not
  // classify; treating it as block keeps it flattening the way it did while generic.
  return content.children.length === 0 ? 'empty' : 'block';
}
