// The headers and footers of each section of a document (`w:headerReference` and
// `w:footerReference`, ECMA-376 Part 1, 17.10.5 and 17.10.2), laid out when a pass reads them.
//
// A document can have a hundred sections, and the first pages of an opening show one of them. So a
// list holds the way to each section's stories, and a section that no pass has reached costs
// nothing. The question what the stories hold is answered from their parts.

import type { OoxmlPart } from '@docx-editor.dev/core/store';
import type { PageFurniture } from './page-furniture-insets.ts';

type SectionFurniture = readonly (PageFurniture | undefined)[];

/** The parts of all stories of a list, where they are known without a layout. */
const partsOf = new WeakMap<SectionFurniture, readonly OoxmlPart[]>();

/**
 * The furniture of `count` sections. `make` lays out that of one section, once. `parts` are those
 * of every story, or undefined when a story can have none.
 */
export function sectionFurnitureList(
  count: number,
  make: (section: number) => PageFurniture | undefined,
  parts: readonly OoxmlPart[] | undefined
): SectionFurniture {
  const list = new Array<PageFurniture | undefined>(count);
  for (let at = 0; at < count; at += 1)
    Object.defineProperty(list, at, {
      configurable: true,
      enumerable: true,
      get() {
        const value = make(at);
        Object.defineProperty(list, at, { enumerable: true, value });
        return value;
      },
    });
  if (parts) partsOf.set(list, parts);
  return list;
}

/** Whether `holds` is true of the part of any story. A story without a part counts as one. */
export function anyFurniturePart(
  { furniture, sectionFurniture }: FurnitureInputs,
  holds: (part: OoxmlPart) => boolean
): boolean {
  const inStories = (one: PageFurniture | undefined): boolean =>
    one !== undefined &&
    [one.headers, one.footers].some((stories) =>
      [...stories.values()].some(({ part }) => !part || holds(part))
    );
  if (inStories(furniture)) return true;
  if (!sectionFurniture) return false;
  const parts = partsOf.get(sectionFurniture);
  if (parts) return parts.some(holds);
  // Linked sections can have the same stories.
  return [...new Set(sectionFurniture)].some((one) => one !== furniture && inStories(one));
}

/** The furniture of a pass: that of its last section, and of each. */
export interface FurnitureInputs {
  readonly furniture?: PageFurniture;
  readonly sectionFurniture?: SectionFurniture;
}
