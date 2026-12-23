// What a layout of a document leaves for the next one.
//
// Separate from the paragraph break cache: the cache stores how a paragraph BREAKS, this stores the
// pages and the blocks on them.

import { adoptSessionBreakCache } from './session-layout-options.ts';
import type { PendingParagraphFrames } from './paragraph-frame-flow.ts';
import type { AnchoredDrawingRecord } from './drawing-layout.ts';
import type { SemanticLayout } from './semantic-records.ts';
import type { PositionedTableAnchorSignal } from './table-float-position.ts';

/** The flow state as it stood immediately before one block was placed. */
export interface FlowCheckpoint {
  /** Completed pages at this point. The prefix of the previous layout that still stands. */
  readonly pageCount: number;
  /** Fragments already on the page being built. */
  readonly pageFragments: readonly import('./semantic-records.ts').BlockFragmentRecord[];
  /** Anchored drawings already collected for the open page. */
  readonly pendingAnchoredDrawings: readonly AnchoredDrawingRecord[];
  /** Local frame paragraphs waiting for their next regular paragraph anchor. */
  readonly pendingParagraphFrames?: PendingParagraphFrames;
  /**
   * Anchored drawings overlap resolution pushed onto the NEXT page, and how many times each
   * drawing has been pushed.
   *
   * Flow state like the rest of this record, and carried for the same reason: a resume that
   * started with an empty list dropped a drawing that the previous pass had deferred but not
   * yet placed, and a convergence that did not compare them accepted a flow that still owed
   * the next page a drawing as equal to one that owed it nothing.
   */
  readonly deferredAnchoredDrawings: readonly AnchoredDrawingRecord[];
  readonly anchorPageDeferCounts: ReadonlyMap<string, number>;
  /** Sheet-positioned tables and zero-line anchors still owed by the open page. */
  readonly pendingPositionedTableTokens?: import('./table-float-position.ts').PendingPositionedTableTokens;
  readonly positionedTableAnchorSignals?: readonly PositionedTableAnchorSignal[];
  /** Fragments of a broken text-anchored table held for later pages (`table-text-carry.ts`). */
  readonly heldTablePages?: import('./table-text-carry.ts').HeldTablePages;
  readonly cursorY: number;
  readonly lineCounter: number;
  /** Trailing paragraph spacing participating in adjacent-spacing collapse. */
  readonly previousSpaceAfter: number;
  /** Active column index when the section uses multiple columns. */
  readonly flowColumnIndex: number;
}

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
  /** The prepared blocks of the section (`section-blocks.ts`), read and written by its pass. */
  prepass: unknown;
  /** The boxes of this section's paragraphs, and where they stand (`kept-pages.ts`). @internal */
  boxes?: import('./boxes/section-boxes.ts').SectionBoxes | null;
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

/** Replace retained incremental state while making new fields an exhaustive compile-time gate. */
export function replaceLayoutSession(target: LayoutSession, source: LayoutSession): void {
  const replacement = {
    previous: source.previous,
    prepass: source.prepass,
    boxes: source.boxes,
    story: source.story,
    stats: source.stats,
  } satisfies LayoutSession & Record<keyof LayoutSession, unknown>;
  Object.assign(target, replacement);
  adoptSessionBreakCache(target, source);
}
