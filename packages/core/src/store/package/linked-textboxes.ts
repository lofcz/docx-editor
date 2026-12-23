// Text that goes on from one text box into the next.
//
// A `wps:txbx` with an `id` holds the text, and each `wps:linkedTxbx` with that `id` shows what
// follows, in the order of `seq` ([MS-ODRAWXML] 2.8.3.2, CT_LinkedTextboxInformation). A VML box names
// the one after it with `mso-next-textbox`. The boxes can stand anywhere in a part.

import type { DrawingProjection } from './drawing-projection.ts';

/** The name of a text box among those of its part, and of the box where its text goes on. */
export interface TextboxLink {
  readonly name: string;
  readonly next?: string;
}

/** What a text box shows of a story that runs through several. */
export interface TextboxChain {
  /** The boxes that the story fills before this one. */
  readonly before: readonly DrawingProjection[];
  /** No box follows: what has no room here is clipped, as in a box of its own. */
  readonly isLast: boolean;
}

export const drawingTextboxLink = (id: string, seq: number): TextboxLink => ({
  name: `${id}#${seq}`,
  next: `${id}#${seq + 1}`,
});

/**
 * Give every box of a chain the story of its first box. `projections` are those of one part, and
 * `index` names the same objects. Nothing changes in a part without linked boxes.
 */
export function linkTextboxes(
  projections: DrawingProjection[],
  index?: Map<string, DrawingProjection>
): void {
  const byName = new Map<string, DrawingProjection>();
  const targets = new Set<string>();
  for (const projection of projections) {
    const link = projection.textboxStory?.link;
    if (!link) continue;
    if (!byName.has(link.name)) byName.set(link.name, projection);
    if (link.next !== undefined) targets.add(link.next);
  }
  if (byName.size < 2) return;
  const linked = new Map<DrawingProjection, DrawingProjection>();
  for (const [name, first] of byName) {
    if (targets.has(name)) continue;
    const chain: DrawingProjection[] = [];
    const seen = new Set<string>();
    for (let at: string | undefined = name; at !== undefined && !seen.has(at);) {
      const box = byName.get(at);
      if (!box) break;
      seen.add(at);
      chain.push(box);
      at = box.textboxStory!.link!.next;
    }
    if (chain.length < 2) continue;
    const { content, contentNodeId } = first.textboxStory!;
    for (const [place, box] of chain.entries()) {
      const story = Object.freeze({
        ...box.textboxStory!,
        content,
        contentNodeId,
        chain: Object.freeze({
          before: Object.freeze(chain.slice(0, place)),
          isLast: place === chain.length - 1,
        }),
      });
      linked.set(box, { ...box, textboxStory: story });
    }
  }
  if (linked.size === 0) return;
  for (const [at, projection] of projections.entries())
    projections[at] = linked.get(projection) ?? projection;
  if (!index) return;
  for (const [id, projection] of index) {
    const own = linked.get(projection);
    if (own) index.set(id, own);
  }
}
