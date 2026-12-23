// Stable, record-only traversal for exporters and other non-DOM consumers.

import type {
  BlockFragmentRecord,
  LineRecord,
  PageRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
  SourceRange,
  StyleSpanRecord,
} from './semantic-records.ts';
import type { AnchoredDrawingRecord } from './drawing-layout.ts';
import { headerFooterAnchoredDrawingOrigin } from './header-footer-drawing-origin.ts';
import { everyStoryOrder } from './document-order.ts';
import { lineSegments, type LineSegment } from './line-segments.ts';
import {
  forEachSemanticStory,
  forEachStoryParagraphFragment,
  ownedTextboxStories,
  type SemanticRootStoryKind,
  type SemanticStoryKind,
  type SemanticStoryVisit,
  type TextboxOwnerRecord,
} from './semantic-record-queries.ts';
import { automaticTextColor, storyTextColor } from './ooxml-shading.ts';

export {
  forEachSemanticDrawing,
  forEachSemanticStory,
  forEachStoryParagraphFragment,
  type SemanticDrawingVisit,
  type SemanticDrawingLayer,
  type SemanticRootStoryKind,
  type SemanticStoryKind,
  type SemanticStoryVisit,
  type StoryDrawingContext,
  type StoryDrawingHost,
  type StoryParagraphFragmentContext,
  type TextboxOwnerRecord,
} from './semantic-record-queries.ts';
import type { StoryTurn } from './story-turns.ts';

/** One span in the engine's published story order. @public */
export interface SemanticSpanVisit {
  readonly page: PageRecord;
  readonly story: SemanticStoryKind;
  /** Root story from which textbox descent began; equal to `story` outside textboxes. */
  readonly rootStory: SemanticRootStoryKind;
  /** Precise root host and absolute origin for story-relative geometry. */
  readonly root: SemanticStoryVisit;
  /** Absolute origin of the immediate root or textbox story containing this span. */
  readonly storyOrigin: Readonly<{ x: number; y: number }>;
  /**
   * Absolute laid-out span bounds in page-stack coordinates, before `storyTurns`. Pass both to
   * `turnStoryBox` for the bounds where turned text paints.
   */
  readonly absoluteBox: import('./semantic-records.ts').LayoutBox;
  /** Turns of a text-box story whose text paints turned, outermost first; absent when upright. */
  readonly storyTurns?: readonly StoryTurn[];
  /** Owning note scope/area where applicable; null for body and page furniture. */
  readonly noteScopeId: string | null;
  readonly noteAreaKind: SemanticStoryVisit['noteAreaKind'];
  /** Zero outside a textbox, otherwise its bounded nesting depth. */
  readonly textboxDepth: number;
  /** Immediate textbox-owning drawing, anchored or inline, or null in the root story. */
  readonly textboxOwner: TextboxOwnerRecord | null;
  /** Root-to-leaf textbox owners, preserving drawing identity for future exporters. */
  readonly textboxPath: readonly TextboxOwnerRecord[];
  /** Enclosing published fragment; use paragraphId for the authored span owner. */
  readonly paragraph: ParagraphFragmentRecord;
  /** Authored paragraph owning this span, including spans merged into another fragment. */
  readonly paragraphId: string;
  readonly line: LineRecord;
  readonly span: StyleSpanRecord;
  /**
   * Model address for authored text. Projected atoms intentionally return null even though
   * their geometry record carries a range used internally by layout.
   */
  readonly sourceRange: SourceRange | null;
  /**
   * RRGGBB of text without a colour of its own: white over dark shading of the paragraph, its cell
   * or the fill of its text box, or the text colour of a shape. Absent for black.
   */
  readonly automaticText?: string;
}

/** Return the model address exporters may use, excluding layout-projected atoms. @public */
export function exportSourceRangeOf(span: StyleSpanRecord): SourceRange | null {
  return span.projected === true ? null : span.range;
}

/** The colour of automatic text in each paragraph of `blocks`; null for black. */
function rememberTextColors(
  blocks: readonly BlockFragmentRecord[],
  around: string | null,
  colors: Map<ParagraphFragmentRecord, string | null>
): void {
  const over = (shading: string | null | undefined): string | null =>
    shading ? automaticTextColor(shading) : around;
  for (const block of blocks) {
    if (block.kind === 'paragraph') colors.set(block, over(block.shading));
    else
      for (const { cells } of block.rows)
        for (const cell of cells)
          rememberTextColors(cell.blocks, cell.revisionShading ? null : over(cell.shading), colors);
  }
}

function visitStory(
  root: SemanticStoryVisit,
  compareSegments: (left: LineSegment, right: LineSegment) => number,
  visitor: (visit: SemanticSpanVisit) => void,
  spanlessMarkers = false
): void {
  const { page, story, host, noteScopeId, noteAreaKind } = root;
  const colors = new Map<ParagraphFragmentRecord, string | null>();
  rememberTextColors(host.fragments, null, colors);
  const automaticTextOf = (
    block: ParagraphFragmentRecord,
    owner: TextboxOwnerRecord | null
  ): { readonly automaticText?: string } => {
    if (owner && !colors.has(block))
      for (const { story: own } of ownedTextboxStories(owner))
        rememberTextColors(own.fragments, storyTextColor(own, owner.vectorShape), colors);
    const color = colors.get(block);
    return color ? { automaticText: color } : {};
  };
  const rootDrawingOrigin =
    story === 'header' || story === 'footer'
      ? (drawing: AnchoredDrawingRecord) =>
          headerFooterAnchoredDrawingOrigin(drawing, root.origin, {
            x: page.box.x,
            y: page.box.y,
          })
      : undefined;
  forEachStoryParagraphFragment(
    host,
    (block, textboxContext) => {
      const { textboxDepth, textboxOwner, textboxPath, storyOrigin, storyTurns } = textboxContext;
      const visitStoryKind = textboxDepth === 0 ? story : 'textbox';
      const automaticText = automaticTextOf(block, textboxOwner);
      if (spanlessMarkers && block.marker && !block.lines.some((line) => line.spans.length > 0)) {
        // A marker with no text beside it: one empty span on the first line carries it.
        const first = block.lines[0];
        if (!first || !block.marker) return;
        const span: StyleSpanRecord = {
          range: {
            paragraphId: block.paragraphId,
            start: first.range.start,
            end: first.range.start,
          },
          text: '',
          props: [],
          style: block.marker.style,
          box: { ...first.box, width: 0 },
        };
        visitor({
          page,
          story: visitStoryKind,
          rootStory: story,
          root,
          storyOrigin,
          absoluteBox: Object.freeze({
            x: storyOrigin.x + span.box.x,
            y: storyOrigin.y + span.box.y,
            width: 0,
            height: span.box.height,
          }),
          ...(storyTurns ? { storyTurns } : {}),
          noteScopeId,
          noteAreaKind,
          textboxDepth,
          textboxOwner,
          textboxPath,
          paragraph: block,
          paragraphId: block.paragraphId,
          line: first,
          span,
          sourceRange: null,
          ...automaticText,
        });
        return;
      }
      for (const line of block.lines) {
        const visual = lineSegments(line);
        const segments = visual.length < 2 ? visual : [...visual].sort(compareSegments);
        for (const segment of segments) {
          for (const span of segment.spans) {
            const visit: SemanticSpanVisit = {
              page,
              story: visitStoryKind,
              rootStory: story,
              root,
              storyOrigin,
              absoluteBox: Object.freeze({
                x: storyOrigin.x + span.box.x,
                y: storyOrigin.y + span.box.y,
                width: span.box.width,
                height: span.box.height,
              }),
              noteScopeId,
              noteAreaKind,
              textboxDepth,
              textboxOwner,
              textboxPath,
              paragraph: block,
              paragraphId: segment.paragraphId,
              line,
              span,
              sourceRange: exportSourceRangeOf(span),
              ...automaticText,
            };
            visitor(storyTurns ? { ...visit, storyTurns } : visit);
          }
        }
      }
    },
    root.origin,
    rootDrawingOrigin
  );
}

/**
 * Visit every published span in page/story order without consulting the source package.
 * With `spanlessMarkers`, a paragraph fragment that publishes a list marker but no span, such
 * as an empty numbered paragraph, is visited once, in order, with an empty span on its first
 * line, so an exporter that paints markers beside spans paints its marker too.
 * @public
 */
export function forEachSemanticSpan(
  layout: SemanticLayout,
  visitor: (visit: SemanticSpanVisit) => void,
  options: { readonly spanlessMarkers?: boolean } = {}
): void {
  // Only a line with multiple w:p elements (CT_P, ECMA-376 Part 1 §17.3.1.22)
  // needs the document-wide paragraph order. Most layouts never need that walk.
  let paragraphOrder: Map<string, number> | undefined;
  const compareSegments = (left: LineSegment, right: LineSegment): number => {
    paragraphOrder ??= new Map(everyStoryOrder(layout).map((id, index) => [id, index]));
    return (
      (paragraphOrder.get(left.paragraphId) ?? Number.MAX_SAFE_INTEGER) -
      (paragraphOrder.get(right.paragraphId) ?? Number.MAX_SAFE_INTEGER)
    );
  };
  forEachSemanticStory(layout, (story) =>
    visitStory(story, compareSegments, visitor, options.spanlessMarkers === true)
  );
}
