import { isContentControl } from '../store/package/content-control-walk.ts';
import { ancestorsOf, parentNodeOf } from '../store/package/ooxml-edit.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import {
  contentControlHoldingParagraph,
  contentControlRecordOf,
  contentControlRecordsInPart,
} from '../layout/content-control-boundary-layout.ts';
import { pagesOf } from '../layout/flow/view/pages-of-layout.ts';
// The content control a selection is IN, for the chrome's active state.
//
// A caret answers with one point. A range that selects a prompt whole runs from the
// control's start to its end, and the head's point sits on the control's outer edge, just
// outside the fragment the hit test consults — so the control that was clearly just clicked
// read as "no control at the caret", its chrome went dark, and its button hid. The range's
// ends are probed a hair inside the selection instead, so a selected prompt keeps its control
// active. Its own module because the surface sits at its line cap.

import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';
import { layoutFrame } from '../layout/layout-frame.ts';
import type { SemanticLayout, ContentControlBoundaryRecord } from '../layout/semantic-records.ts';
import { typingPlace } from './typing-place.ts';
import type { SemanticSelection, SemanticPosition } from '../layout/semantic-interaction.ts';
import { caretAt, contentControlAtSemantic } from '../layout/semantic-interaction.ts';
import type { TextMeasurer } from '../layout/semantic-records.ts';

/** A quarter point inside the fragment edge: enough to be inside, too small to cross a glyph. */
const INSIDE = 0.25;

/**
 * The control the selection is in. The point on the page finds it, and the paragraph has the last
 * word: content wider than its cell reaches over the next cell, where the point names the control
 * of the content and not the one that holds the caret. Text typed for the wrong control is refused.
 */
export function contentControlAtSelection(
  layout: SemanticLayout,
  selection: SemanticSelection,
  measurer: TextMeasurer,
  part: OoxmlPart
): ContentControlBoundaryRecord | null {
  const found = contentControlAtPoint(layout, selection, measurer);
  if (!found || (found.level === 'inline' && !found.range)) return found;
  const holds = ({ paragraphId }: SemanticPosition): boolean =>
    found.range
      ? found.range.paragraphId === paragraphId
      : ancestorsOf(part, paragraphId).some(({ id }) => id === found.id);
  if (holds(selection.head) || holds(selection.anchor)) return found;
  const owner = contentControlHoldingParagraph(part, selection.head.paragraphId);
  return owner && (contentControlRecordOf(layout, owner.id) ?? owner);
}

function contentControlAtPoint(
  layout: SemanticLayout,
  selection: SemanticSelection,
  measurer: TextMeasurer
): ContentControlBoundaryRecord | null {
  const probe = (position: SemanticPosition, shiftX: number) => {
    const caret = caretAt(layout, position, measurer);
    if (!caret) return null;
    return contentControlAtSemantic(layout, {
      x: caret.x + shiftX,
      y: caret.y + caret.height / 2,
      pageIndex: caret.pageIndex,
    });
  };
  const collapsed =
    selection.anchor.paragraphId === selection.head.paragraphId &&
    selection.anchor.offset === selection.head.offset;
  // A caret on a control's trailing edge is still IN the control: typing there
  // continues the field, and ArrowRight is what leaves it. The edge itself hit-tests outside,
  // and a hair to its left is not always the control: an automatic inter-script gap
  // (`w:autoSpaceDE`/`w:autoSpaceDN`) before the next text puts the caret past that gap. An
  // inline control's model range answers the edge without geometry. It is asked first: a
  // zero-width prompt that starts at the same edge hit-tests at the caret's own x.
  const ending = collapsed ? endingAt(layout, selection.head) : null;
  if (ending) return ending;
  const atHead = probe(selection.head, 0);
  if (atHead) return atHead;
  if (collapsed) return probe(selection.head, -INSIDE);
  const headFirst =
    selection.head.paragraphId === selection.anchor.paragraphId &&
    selection.head.offset < selection.anchor.offset;
  // The end of the range sits on the control's outer edge; step inward from both ends.
  return (
    probe(selection.head, headFirst ? INSIDE : -INSIDE) ??
    probe(selection.anchor, headFirst ? -INSIDE : INSIDE)
  );
}

/**
 * The innermost non-empty inline control whose content ends at `position`. A prompt is left
 * out: typing replaces a prompt rather than continuing it, so its edge does not claim the caret.
 */
function endingAt(
  layout: SemanticLayout,
  position: SemanticPosition
): ContentControlBoundaryRecord | null {
  let best: ContentControlBoundaryRecord | null = null;
  const read = (controls: readonly ContentControlBoundaryRecord[]): void => {
    for (const control of controls) {
      const range = control.range;
      if (!range || range.paragraphId !== position.paragraphId) continue;
      if (range.end !== position.offset || range.start === range.end || control.placeholder)
        continue;
      if (!best || control.nestingDepth > best.nestingDepth) best = control;
    }
  };
  if (!layout.contentControls?.length) return null;
  for (const at of pagesOf(layout).indexesNaming(position.paragraphId))
    read(layout.pages[at]!.contentControls ?? []);
  const found = best as ContentControlBoundaryRecord | null;
  return found && (contentControlRecordOf(layout, found.id) ?? found);
}

/**
 * Cache body chrome reads by the layout and selection identities that determine them. While a
 * caret types in plain runs and every line keeps its place, the control around it stays.
 */
export function memoizedContentControlSelection(
  layoutOf: () => SemanticLayout,
  selectionOf: () => SemanticSelection,
  resolve: () => ContentControlBoundaryRecord | null,
  session: Pick<TreeDocxSessionView, 'part' | 'structureRevision'>
): () => ContentControlBoundaryRecord | null {
  let previousLayout: SemanticLayout | undefined;
  let previousSelection: SemanticSelection | undefined;
  let typing: { place: string | null; structure: number; frame: object } | undefined;
  let result: ContentControlBoundaryRecord | null = null;
  return () => {
    const layout = layoutOf(),
      selection = selectionOf();
    if (layout !== previousLayout || selection !== previousSelection) {
      const next = {
        place: typingPlace(session.part(), selection),
        structure: session.structureRevision(),
        frame: layoutFrame(layout),
      };
      const stands =
        next.place !== null &&
        next.place === typing?.place &&
        next.structure === typing.structure &&
        next.frame === typing.frame;
      if (!stands) result = resolve();
      typing = next;
      previousLayout = layout;
      previousSelection = selection;
    }
    return result;
  };
}

/** The retained caret is outside this prompt, but can remain inside an enclosing control. */
export function controlOutsidePrompt(
  part: import('../store/package/ooxml-tree.ts').OoxmlPart,
  promptId: string,
  layout: SemanticLayout
): ContentControlBoundaryRecord | null {
  for (let node = parentNodeOf(part, promptId); node; node = parentNodeOf(part, node.id)) {
    if (isContentControl(node)) {
      const id = node.id;
      return (
        contentControlRecordOf(layout, id) ??
        contentControlRecordsInPart(part).find((record) => record.id === id) ??
        null
      );
    }
  }
  return null;
}
