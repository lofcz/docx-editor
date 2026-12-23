// The last step of a layout pass: page-level results that read the finished pages.

import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { attachContentControlBoundaries } from './content-control-boundary-layout.ts';
import { withoutContentControls, type PassControls } from './content-control-quiet-pass.ts';
import { keepFrameInPlace } from './layout-frame.ts';
import { withSectionBreakMarks } from './section-break-marks.ts';
import type { DocumentSection } from './section-properties.ts';
import { alignSectionPagesVertically, sectionsAlignVertically } from './section-vertical-align.ts';
import type { SemanticLayout } from './semantic-records.ts';

/** The pages with the bounds of their content controls and their section-break marks. */
const withPageMarks = (
  pages: SemanticLayout,
  part: OoxmlPart,
  controls: PassControls,
  allBlocks: readonly OoxmlElement[]
): SemanticLayout =>
  withSectionBreakMarks(
    controls.empty
      ? withoutContentControls(pages)
      : attachContentControlBoundaries(pages, part, controls.token),
    part,
    allBlocks
  );

/** Readers get the list that they have when it holds the same pages. */
const onKnownList = (layout: SemanticLayout, known: SemanticLayout | undefined): SemanticLayout =>
  known !== undefined &&
  known.pages !== layout.pages &&
  known.pages.length === layout.pages.length &&
  layout.pages.every((page, index) => page === known.pages[index])
    ? { ...layout, pages: known.pages }
    : layout;

/**
 * Publish a finished pass: section vertical alignment, content-control boundaries, and
 * section-break marks.
 *
 * `published` is what consumers read. `retained` is what the layout session keeps for the
 * next pass. It holds top-aligned pages, because the next pass flows against them and reuses
 * them; the two are the same layout when no page moves. `known` is what the pass before retained.
 */
export function publishLayoutPass(
  layout: SemanticLayout,
  part: OoxmlPart,
  controls: PassControls,
  allBlocks: readonly OoxmlElement[],
  sections: readonly DocumentSection[],
  blocks: readonly OoxmlElement[],
  known?: SemanticLayout
): { readonly published: SemanticLayout; readonly retained: SemanticLayout } {
  const publish = (pages: SemanticLayout): SemanticLayout =>
    withPageMarks(pages, part, controls, allBlocks);
  // Align the RETAINED pages, not the raw ones: the next pass hands back the retained pages,
  // so the per-page alignment memo must be keyed on them, or every page moves and repaints
  // again on a pass that changed nothing.
  const retained = onKnownList(publish(layout), known);
  const aligned = alignSectionPagesVertically(retained, sections, blocks);
  if (known && aligned === retained) keepFrameInPlace(known, retained);
  return { published: aligned === retained ? retained : publish(aligned), retained };
}

/**
 * {@link publishLayoutPass} for the pages that a pass shows before it ends. A page that stands
 * comes out as the same object as from the finished pass, so nothing is painted for it again.
 * Only the pages that the pass completed are aligned: those after them come from the published
 * layout and are aligned already.
 */
export function interimPublisher(
  part: OoxmlPart,
  controls: PassControls,
  allBlocks: readonly OoxmlElement[],
  sections: readonly DocumentSection[],
  blocks: readonly OoxmlElement[]
): (layout: SemanticLayout, completed: number) => SemanticLayout {
  return (layout, completed) => {
    const shown = withPageMarks(layout, part, controls, allBlocks);
    if (!sectionsAlignVertically(sections)) return shown;
    const aligned = alignSectionPagesVertically(shown, sections, blocks, completed);
    return aligned === shown ? shown : withPageMarks(aligned, part, controls, allBlocks);
  };
}

/** `layout` labelled with the revision `displayMode` it shows. */
export function withLayoutDisplayMode(
  layout: SemanticLayout,
  displayMode: SemanticLayout['displayMode']
): SemanticLayout {
  if (layout.displayMode === displayMode) return layout;
  const { contentControls, controlContextToken, ...base } = layout;
  return {
    ...base,
    displayMode,
    ...(contentControls !== undefined ? { contentControls } : {}),
    ...(controlContextToken !== undefined ? { controlContextToken } : {}),
  };
}
