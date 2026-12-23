// Text that the host writes and draws itself, such as the heading of a part of a lesson.
//
// It stands in the document, so Word shows it, but the host paints its own heading over it. What a
// reader writes there nobody sees. So a search does not find it, a replacement leaves it alone, and
// what is dropped on it lands on the next line below that takes text.

import type { Editor } from '../contracts/editor.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { SurfacePointHit } from './surface-pointer.ts';

type IsHostText = (paragraphId: string) => boolean;

const hostTexts = new WeakMap<object, IsHostText>();

/** Which paragraphs the host of an editor or a surface keeps for itself. Undefined for none. */
export function hostTextOf(owner: object): IsHostText | undefined {
  return hostTexts.get(owner);
}

/**
 * Keep searches, replacements and drops out of the paragraphs that the host writes and draws
 * itself. `isHostText` is asked with the ID of a paragraph when a match or a drop reaches it. It
 * applies to the document that is open now; call it again after another one opened. Returns the
 * release.
 *
 * @example
 * ```ts
 * const release = keepOutOfHostText(editor, (paragraphId) => headings.has(paragraphId));
 * ```
 *
 * @public
 */
export function keepOutOfHostText(
  editor: Editor & { readonly surface: PaginatedSurface | null },
  isHostText: (paragraphId: string) => boolean
): () => void {
  const owners = [editor, editor.surface].filter((owner) => owner !== null);
  for (const owner of owners) hostTexts.set(owner, isHostText);
  return () => {
    for (const owner of owners) if (hostTexts.get(owner) === isHostText) hostTexts.delete(owner);
  };
}

/** The matches outside the host's own text; the same list when it has none. */
export function outsideHostText<Match extends { readonly blockId: string }>(
  owner: object,
  matches: readonly Match[]
): readonly Match[] {
  const isHostText = hostTexts.get(owner);
  if (!isHostText || !matches.some(({ blockId }) => isHostText(blockId))) return matches;
  return matches.filter(({ blockId }) => !isHostText(blockId));
}

/** How far below the pointer a drop looks for its line, and in which steps, in CSS pixels. */
const REACH_PX = 240;
const STEP_PX = 6;

/** Where a drop at a point lands: there, or on the next line below that is not the host's. */
export function dropPointAt(
  surface: Pick<PaginatedSurface, 'pointAt'>,
  x: number,
  y: number
): SurfacePointHit | null {
  const isHostText = hostTexts.get(surface);
  let point = surface.pointAt(x, y);
  if (!isHostText) return point;
  const taken = () => point !== null && isHostText(point.hit.position.paragraphId);
  for (let below = STEP_PX; taken() && below <= REACH_PX; below += STEP_PX)
    point = surface.pointAt(x, y + below);
  return taken() ? null : point;
}
