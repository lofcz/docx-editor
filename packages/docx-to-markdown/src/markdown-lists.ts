import type { ParagraphFragmentRecord } from '@docx-editor.dev/core/layout';
import { logicalBlocks, mergeRows, type LogicalBlock } from './markdown-logical.ts';

function markerWidth(marker: NonNullable<ParagraphFragmentRecord['marker']>): number {
  return (marker.numFmt === 'bullet' ? '-' : `${marker.ordinal ?? 1}.`).length + 1;
}

/** Where each list item starts in Markdown: below the text of the items that hold it. */
export function indexLists(
  blocks: readonly LogicalBlock[],
  indentation: Map<string, number>,
  markers: Map<string, NonNullable<ParagraphFragmentRecord['marker']>>
): void {
  const ancestorWidths = new Map<number, number>();
  let previous: ParagraphFragmentRecord['marker'];
  /** The last item of each level that the next item can still follow. */
  const open = new Map<number, NonNullable<ParagraphFragmentRecord['marker']>>();
  for (const block of blocks) {
    if (block.kind === 'table') {
      ancestorWidths.clear();
      open.clear();
      previous = undefined;
      for (const row of mergeRows(block.fragments, false)) {
        for (const cell of row.cells) {
          indexLists(logicalBlocks(cell.blocks), indentation, markers);
        }
      }
      continue;
    }
    const first = block.fragments[0];
    if (!first) continue;
    const marker = block.fragments.find((fragment) => fragment.marker)?.marker;
    if (!marker) {
      ancestorWidths.clear();
      open.clear();
      previous = undefined;
      continue;
    }
    // A nested list can have a numbering definition of its own: bullets under one item, numbers
    // under the next. Two numbered lists that meet at one level stay apart, because Markdown
    // would count the second one on. A level restart is a new instance of the same definition.
    // Older layout records identify only the instance, so keep their original boundary.
    const sibling = open.get(marker.level);
    const apart =
      marker.abstractNumId === undefined
        ? previous?.numId !== marker.numId
        : sibling !== undefined &&
          sibling.numFmt !== 'bullet' &&
          marker.numFmt !== 'bullet' &&
          sibling.numId !== marker.numId &&
          sibling.abstractNumId !== marker.abstractNumId;
    if (apart) ancestorWidths.clear();
    previous = marker;
    open.set(marker.level, marker);
    for (const level of open.keys()) if (level > marker.level) open.delete(level);
    let columns = 0;
    for (let level = 0; level < marker.level; level += 1) {
      columns += ancestorWidths.get(level) ?? 0;
    }
    indentation.set(first.paragraphId, columns);
    markers.set(first.paragraphId, marker);
    ancestorWidths.set(marker.level, markerWidth(marker));
    for (const level of ancestorWidths.keys()) {
      if (level > marker.level) ancestorWidths.delete(level);
    }
  }
}
