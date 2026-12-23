// Whether anything in a container can take a paragraph out of its flow.
//
// Two things do: a hidden paragraph mark (`hidden-paragraph-mark.ts`) and field codes that go on
// over a paragraph mark (`field-instruction-paragraphs.ts`). Both are rare, and a caret read that
// asks for them walked every block of the container after each Enter. These counts follow the
// edits of the list, so nearly every document answers from the blocks that changed.

import type { OoxmlNode } from '@docx-editor.dev/core/store';
import { ChildCounter } from '../store/package/child-edits.ts';
import { FIELD, paragraphContentFlags } from '../store/package/paragraph-content-flags.ts';
import { blockStoryContainerChildren } from '../store/package/story-blocks.ts';
import { mayHaveRevisionSite } from '../store/store/revision-site-candidates.ts';
import { fieldMarkersOf } from './field-instruction-paragraphs.ts';
import { paragraphMarkHidden } from './hidden-paragraph-mark.ts';
import type { RevisionAuthorFilter, RevisionDisplayMode } from './revision-projection.ts';

/** Counts children that are such a paragraph, or a control in the same flow that holds one. */
const paragraphCounter = (test: (paragraph: OoxmlNode) => boolean): ChildCounter => {
  const counter: ChildCounter = new ChildCounter((node) => {
    if (node.kind === 'paragraph') return test(node);
    const inside = blockStoryContainerChildren(node);
    return inside !== null && counter.count(inside) > 0;
  });
  return counter;
};

/** Whether the codes of a field that begins in the paragraph go on after its mark (17.16.18). */
function leavesFieldCodesOpen(paragraph: OoxmlNode): boolean {
  if (!(paragraphContentFlags(paragraph) & FIELD)) return false;
  // Whether each open field is in its codes, innermost last.
  const open: boolean[] = [];
  for (const marker of fieldMarkersOf(paragraph)) {
    if (marker === 'begin') open.push(true);
    else if (marker === 'separate') {
      if (open.length > 0) open[open.length - 1] = false;
    } else if (marker === 'end') open.pop();
  }
  return open.includes(true);
}

const openCodes = paragraphCounter(leavesFieldCodesOpen);
const hiddenMarks = paragraphCounter(paragraphMarkHidden);
const revisedParagraphs = paragraphCounter(mayHaveRevisionSite);

/** Whether field codes can hold paragraph marks among `children`, as the tree stores them. */
export const mayHoldFieldCodeMarks = (children: readonly OoxmlNode[]): boolean =>
  openCodes.count(children) > 0;

/**
 * Whether the view can leave paragraphs of `children` out of the flow. A view that hides
 * revisions can also show an earlier mark or hide a field character, so there a tracked change
 * is enough.
 */
export function mayRemoveParagraphs(
  children: readonly OoxmlNode[],
  mode: RevisionDisplayMode,
  filter?: RevisionAuthorFilter
): boolean {
  return (
    hiddenMarks.count(children) > 0 ||
    openCodes.count(children) > 0 ||
    ((mode !== 'all-markup' || filter !== undefined) && revisedParagraphs.count(children) > 0)
  );
}
