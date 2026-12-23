import { carryLayoutReadCaches } from './layout-read-caches.ts';
import { notesHoldReferences, resolveBodyRefFields } from './style-separator-ref.ts';
import { storyHasListNumFields } from './field-listnum-scan.ts';
import { holdsReferences } from './field-ref.ts';
import { firstCountingBlocks } from './hidden-paragraph-mark.ts';
import { storyLayout } from './flow/story-layout.ts';
// Semantic paragraph layout over the canonical tree (tasks 7.1, 7.3).
// Produces the revision-tagged records in `semantic-records.ts`: pages, paragraph fragments,
// lines and style spans, each carrying a stable source range. It reads the CANONICAL TREE
// and a measurement port, never the DOM and never ProseMirror.
//
// Lines that fit stay on the page. The remaining lines continue on the next page.
// Both fragments keep the same paragraph ID so selection treats them as one paragraph.

import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { DEFAULT_REVISION_DISPLAY_MODE } from './revision-projection.ts';
import {
  interimPublisher,
  publishLayoutPass,
  withLayoutDisplayMode,
} from './layout-pass-publish.ts';
import { storyBlocks } from './story-roots.ts';
import { withDrawingSourceOrder } from './inline-drawing-source.ts';
import { controlsForPass } from './content-control-quiet-pass.ts';
import { enumerateDocumentSectionsFromBlocks } from './section-properties.ts';
import { inheritNotesLayoutInput } from './note-layout-input.ts';
import { documentProjectionOptions } from './document-property-context.ts';
import { type SemanticLayout } from './semantic-records.ts';
import {
  NEAR_ITEMS,
  nearListItems,
  withResolvedListItems,
  sessionListItemSteps,
} from './list-resolve.ts';
import type { NearListItems } from './near-list-items.ts';
import { storyMovesListNumbers, withTrackedListNumbers } from './list-number-changes.ts';
import { relabelListMarkers } from './list-marker-reuse.ts';
import { limitBodyBlocks } from './body-block-limit.ts';
import { forgetOpeningPageRefs, checkOpeningRefs } from './field-pageref-opening.ts';
import { sessionLayoutOptions } from './session-layout-options.ts';
import { withAlignedProgress } from './interim-layout.ts';
import {
  drainLayoutSteps,
  stepsInFieldScope,
  withFieldScope,
  type LayoutSteps,
} from './layout-steps.ts';
import type { SemanticLayoutOptions } from './semantic-layout-options.ts';

/**
 * Lay one story part out into pages.
 *
 * The engine's layout entry point. Walks body, header, footer and note roots, flattens block
 * SDTs, paginates tables with header-row repeats and vertical merges, and resolves every
 * paragraph through the style cascade.
 *
 * Incremental when given a {@link LayoutSession}: per-block cache keys plus flow checkpoints mean
 * a pass that changes nothing returns the previous pages by identity.
 */
export function layoutSemanticDocument(
  part: OoxmlPart,
  revision: number,
  options: SemanticLayoutOptions
): SemanticLayout {
  return withFieldScope(options, () =>
    drainLayoutSteps(layoutSemanticDocumentSteps(part, revision, options))
  );
}

/**
 * Runs {@link layoutSemanticDocument} in steps so the host can yield to input.
 * @internal
 */
export function layoutSemanticDocumentSteps(
  part: OoxmlPart,
  revision: number,
  options: SemanticLayoutOptions
): LayoutSteps<SemanticLayout> {
  const opts = sessionLayoutOptions(options);
  return stepsInFieldScope(options, layoutInModeSteps(part, revision, opts));
}

function* layoutInModeSteps(
  part: OoxmlPart,
  revision: number,
  options: SemanticLayoutOptions
): LayoutSteps<SemanticLayout> {
  // ONE revision projection for both. Section block ranges index this exact list; using a
  // different display mode or author predicate maps filtered blocks to the wrong geometry.
  const displayMode = options.displayMode ?? DEFAULT_REVISION_DISPLAY_MODE;
  const authorFilter = options.revisionAuthorFilter;
  const { blocks, all: allBlocks } = limitBodyBlocks(
    storyBlocks(part, displayMode, authorFilter, options.styleCascade, options.numberingIndex),
    options
  );
  // A prefix that cuts nothing IS the document: its page fields and footnote search are final.
  if (options.bodyBlockLimit !== undefined && blocks.length === allBlocks.length)
    options = { ...options, bodyBlockLimit: undefined };
  const sections = enumerateDocumentSectionsFromBlocks(part, blocks).sections;
  if (blocks.length >= 512) yield;
  const projection = documentProjectionOptions(part, options, displayMode, allBlocks);
  const drawingOptions = withDrawingSourceOrder(projection, part);
  if (blocks.length >= 512) yield;
  // A number follows from the paragraphs before it, so an opening counts as far as its blocks.
  // Only a field can show a number or a text from further down.
  const readsStory =
    blocks === allBlocks ||
    holdsReferences(blocks) ||
    storyHasListNumFields(blocks) ||
    notesHoldReferences(options);
  const countedBlocks = readsStory ? allBlocks : firstCountingBlocks(allBlocks, blocks.length);
  const before = options.session?.previous ?? undefined;
  type Lists = Pick<SemanticLayoutOptions, 'numberingIndex' | 'listItems'>;
  /** The body with the list items of `optionsWithLists`. The answer publishes its pages. */
  const bodySteps = function* (
    optionsWithLists: typeof drawingOptions & Lists
  ): LayoutSteps<() => SemanticLayout> {
    // Resolve REF targets across the whole body, including targets beyond the opening cut.
    // Share the bookmark and numbering context with sections and notes. It is null without REF.
    // NOTEREF uses the same section bounds and note properties as the note areas.
    if (blocks.length >= 512) yield;
    const refFields = readsStory
      ? resolveBodyRefFields(
          part,
          allBlocks,
          blocks === allBlocks
            ? sections
            : enumerateDocumentSectionsFromBlocks(part, allBlocks).sections,
          optionsWithLists
        )
      : null;
    const optionsForBody =
      refFields === null ? optionsWithLists : { ...optionsWithLists, refFields };
    const check = checkOpeningRefs(part, revision, options, refFields, layoutSemanticDocumentSteps);
    if (check) yield* check;

    /** `known` is the layout that readers have. */
    const finish = (layout: SemanticLayout, known: SemanticLayout | undefined): SemanticLayout => {
      let projected = withLayoutDisplayMode(layout, displayMode);
      // Reused records keep the labels they were laid out with; renumbered ones get theirs here.
      // A sliced open's prefix passes only append blocks, which renumber nothing before them.
      if (options.session && options.bodyBlockLimit === undefined) {
        forgetOpeningPageRefs(options.session);
        projected = relabelListMarkers(projected, optionsWithLists.listItems, options.measurer);
      }
      const pass = publishLayoutPass(projected, part, controls, allBlocks, sections, blocks, known);
      carryLayoutReadCaches(layout, pass.published, pass.retained, known);
      if (options.session) options.session.previous = pass.retained;
      return pass.published;
    };

    // Notes inherit the body's projector seams and document properties (link, field link, doc
    // props) unless the notes input pinned its own — see `inheritNotesLayoutInput`. The REF
    // context rides along the same way: the note flow folds each paragraph's resolved values
    // into its break key and the notes-pass fingerprint folds the values token, so a
    // renumbering edit repaints the notes that cite the renumbered target.
    const notesInput =
      options.notes &&
      inheritNotesLayoutInput(options.notes, refFields ? { ...options, refFields } : options);
    const controls = controlsForPass(part, options);
    const publishInterim = interimPublisher(part, controls, allBlocks, sections, blocks);
    const layout = yield* withAlignedProgress(
      storyLayout({ part, revision, blocks, sections, options: optionsForBody, notes: notesInput }),
      publishInterim
    );
    return () => finish(layout, before);
  };

  // The pages in view need the numbers near the edit, and a page further down the numbers up to it.
  // A pass that goes on to the last page counts all of them.
  const isDeferrable =
    options.pageAfterView !== undefined &&
    options.bodyBlockLimit === undefined &&
    !(displayMode === 'all-markup' && storyMovesListNumbers(allBlocks));
  for (let count = NEAR_ITEMS; options.session && isDeferrable; count *= 4) {
    const near = nearListItems(drawingOptions, allBlocks, options.session, count);
    if (!near || !(yield* nearSteps(bodySteps(near), near.listItems, options.pageAfterView!)))
      break;
  }
  const optionsWithLists = withTrackedListNumbers(
    options.session
      ? yield* sessionListItemSteps(drawingOptions, countedBlocks, options.session)
      : withResolvedListItems(drawingOptions, countedBlocks),
    drawingOptions,
    { part, displayMode, authorFilter, blocks: countedBlocks, session: options.session }
  );
  return (yield* bodySteps(optionsWithLists))();
}

/**
 * The steps while somebody waits for a page (`wanted`), and each report whose pages have all their
 * numbers. Answers whether a page is waited for that needs more items than were counted.
 */
function* nearSteps(
  steps: LayoutSteps<unknown>,
  items: NearListItems,
  wanted: () => number | undefined
): LayoutSteps<boolean> {
  for (;;) {
    const { done, value: progress } = steps.next();
    if (done) return false;
    const covers = progress?.coversView === true;
    if (covers && !items.stands(progress.pages)) return true;
    yield progress;
    if (covers && (wanted() ?? -1) < progress.pages.length) return false;
  }
}

export * from './semantic-layout-exports.ts';
