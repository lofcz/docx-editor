// A block whose new record says exactly what its painted element already shows.

import { sameContent } from '../layout/flow/view/same-content.ts';
import type { BlockFragmentRecord } from '../layout/semantic-records.ts';
import { planMovedBlock } from './semantic-paint-moved-block.ts';
import {
  moveRelativeBox,
  reflowParagraph,
  type ParagraphReflowPaint,
} from './semantic-paint-paragraph-reflow.ts';

const PAGE_ORIGIN = { x: 0, y: 0 };

/** Values compared before a block is repainted instead; a long table is cheaper to paint. */
const COMPARISON_BUDGET = 20_000;

function plainObject(value: object): boolean {
  const prototype = Object.getPrototypeOf(value) as unknown;
  return prototype === Object.prototype || prototype === null;
}

/**
 * Structural equality over layout records: arrays and plain objects by content, everything
 * else by identity. A Map, a Set or a class instance has state `Object.keys` cannot see, so
 * only the same object counts as equal.
 */
function sameRecord(left: unknown, right: unknown, budget: { left: number }): boolean {
  if (left === right) return true;
  if (--budget.left < 0) return false;
  if (typeof left !== 'object' || typeof right !== 'object' || left === null || right === null)
    return false;
  if (Array.isArray(left)) {
    if (!Array.isArray(right) || left.length !== right.length) return false;
    for (let index = 0; index < left.length; index += 1)
      if (!sameRecord(left[index], right[index], budget)) return false;
    return true;
  }
  if (Array.isArray(right) || !plainObject(left) || !plainObject(right)) return false;
  const keys = Object.keys(left);
  // Layout usually creates both records in the same order. A matching
  // own key needs no further lookup. Still allow another property order.
  const other = Object.keys(right);
  if (keys.length !== other.length) return false;
  for (let index = 0; index < keys.length; index++) {
    const key = keys[index]!;
    if (key !== other[index] && !Object.hasOwn(right, key)) return false;
    const a = (left as Record<string, unknown>)[key];
    const b = (right as Record<string, unknown>)[key];
    if (a !== b && !sameRecord(a, b, budget)) return false;
  }
  return true;
}

/**
 * The element painted for an equal record of the same block, if the previous pass had one.
 *
 * Layout places every block after an edit again until the flow settles, and a block placed
 * again is a new record even where nothing about it moved. Identity alone repainted every
 * such block on the page per keystroke. Paint is a function of the record and the paint
 * parameters, and the caller only asks under unchanged parameters, so an equal record means
 * the element in hand is what painting would build.
 */
export function equalBlockElement(
  prior: readonly [BlockFragmentRecord, HTMLElement] | undefined,
  fragment: BlockFragmentRecord,
  paint?: ParagraphReflowPaint
): HTMLElement | undefined {
  if (prior) {
    const [record, element] = prior;
    if (record.id !== fragment.id) return undefined;
    if (paint && sameContent(record, fragment)) {
      const move = planMovedBlock(element, record, fragment, paint.scale);
      move?.();
      if (move) return element;
    }
    if (sameRecord(record, fragment, { left: COMPARISON_BUDGET })) return element;
    // A disclosure can move a following paragraph down the same sheet. Its line and
    // run positions are relative to that paragraph once painted, as in table cells.
    if (
      paint &&
      record.kind === 'paragraph' &&
      fragment.kind === 'paragraph' &&
      record.box.y !== fragment.box.y &&
      record.box.x === fragment.box.x &&
      record.box.width === fragment.box.width &&
      reflowParagraph(element, record, fragment, paint)
    ) {
      moveRelativeBox(
        element.style,
        record.box,
        PAGE_ORIGIN,
        fragment.box,
        PAGE_ORIGIN,
        paint.scale
      );
      return element;
    }
    return undefined;
  }
  return undefined;
}
