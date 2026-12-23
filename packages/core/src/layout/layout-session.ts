// What a layout of a document leaves for the next one.
//
// Separate from the paragraph break cache: the cache stores how a paragraph BREAKS, this stores the
// pages and the blocks on them.

import type { SemanticLayout } from './semantic-records.ts';

/**
 * What the last layout pass actually did — the observable evidence that incremental layout is
 * working.
 *
 * `reusedPages` and `fullPasses` are the ones that matter: a typing keystroke that rebuilds every
 * page produces identical output and unusable performance, so the tests assert on these rather
 * than on the rendered result.
 */
export interface LayoutSessionStats {
  /** Paragraphs placed by the last pass, against the number in the document. */
  readonly placed: number;
  readonly total: number;
  /** Pages carried over from the previous layout without being rebuilt. */
  readonly reusedPages: number;
  /** Passes that could not resume and laid the document out from the top. */
  readonly fullPasses: number;
}

/**
 * What one layout of a document leaves for the next one.
 *
 * A caller creates one and hands the SAME object back each pass. With it a pass lays out the blocks
 * that an edit changed and the pages that read them. A pass that changes nothing gives back the
 * pages it had. A section of a document with several has one of its own (`StoryState.sections`).
 */
export interface LayoutSession {
  /** @internal Mutable across passes; a caller only creates one and passes it back. */
  previous: SemanticLayout | null;
  /** The prepared blocks of the section, read and written by its pass. @internal */
  prepass: import('./section-blocks.ts').SectionBlocks | null;
  /** The boxes of this section's paragraphs, and where they stand. @internal */
  boxes?: import('./boxes/paragraph-boxes.ts').ParagraphBoxes | null;
  /** The pages of the whole body in the page flow (`flow/story-layout.ts`). @internal */
  story?: import('./flow/story-layout.ts').StoryState | null;
  stats: LayoutSessionStats;
}

/**
 * A layout session, retained across revisions by the caller.
 */
export function createLayoutSession(): LayoutSession {
  return {
    previous: null,
    prepass: null,
    boxes: null,
    story: null,
    stats: { placed: 0, total: 0, reusedPages: 0, fullPasses: 0 },
  };
}
