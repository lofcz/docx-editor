// How a body paragraph breaks into lines, apart from the page it stands on.
//
// The story flow and the update of one text box ask here with the same inputs, so a line never
// depends on which of them asked.

import {
  bodyContentBounds,
  bodyParagraphOptionFlow,
  bodyParagraphPlacementFlow,
  framedParagraphFlow,
} from '../body-paragraph-flow.ts';
import type { BodyPageFieldContext } from '../field-page-furniture.ts';
import type { RefFieldContext } from '../field-ref.ts';
import { inlineDrawingFlow } from '../inline-textbox-flow.ts';
import type { createListFirstLineMetrics } from '../list-marker.ts';
import type { ParagraphBreakRequest } from '../paragraph-break-request.ts';
import type { RevisionAuthorFilter, RevisionDisplayMode } from '../revision-projection.ts';
import type { PreparedBlock } from '../section-prepass-types.ts';
import type { BlockLayoutOptions } from '../semantic-layout-options.ts';
import type { TextMeasurer } from '../semantic-records.ts';
import type { StyleCascadeTable } from '../style-cascade.ts';
import type { HostedStoryFlowDeps } from '../table-flow-deps.ts';

export type PreparedParagraph = Extract<PreparedBlock, { readonly kind: 'paragraph' }>;

/** What all paragraphs of one section break with. */
export interface ParagraphLinesContext {
  readonly options: BlockLayoutOptions;
  readonly measurer: TextMeasurer;
  readonly producer: string;
  readonly styleCascade: StyleCascadeTable | undefined;
  readonly displayMode: RevisionDisplayMode;
  readonly authorFilter: RevisionAuthorFilter | undefined;
  readonly refFields: RefFieldContext | undefined;
  readonly bodyPageFields: BodyPageFieldContext;
  readonly hostedStory: HostedStoryFlowDeps | undefined;
  readonly firstLineSlotOf: ReturnType<typeof createListFirstLineMetrics>;
}

/** Where a paragraph meets the floats of its page. */
export type ParagraphLinesPlace = Parameters<typeof bodyParagraphPlacementFlow>[0];

/**
 * The request that breaks `entry` from `startOffset` on. Without a `place` it stands clear of
 * all floats and anchors none, so its lines are the same everywhere.
 */
export function paragraphLinesRequest(
  context: ParagraphLinesContext,
  entry: PreparedParagraph,
  startOffset = 0,
  place?: ParagraphLinesPlace,
  /** The width of the column, in a section with more than one. */
  columnWidth?: number
): Omit<ParagraphBreakRequest, 'cache' | 'cacheKey'> {
  const { options, authorFilter, refFields } = context;
  const { paragraph, indent, available } = entry;
  const { contentLeft, contentRight } = bodyContentBounds(indent, available, columnWidth);
  return {
    bodyLineUnit: options.paragraphLineUnitPt ?? null,
    compatibilityMode: options.compatibilityMode,
    paragraph,
    paragraphId: paragraph.id,
    indentLeft: indent.left,
    available,
    measurer: context.measurer,
    formatting: entry,
    producer: context.producer,
    styleCascade: context.styleCascade,
    tabStops: entry.tabStops,
    flow: {
      ...context.firstLineSlotOf(entry),
      startOffset,
      marginExtent: { left: 0, right: indent.left + available + indent.right },
      ...bodyParagraphOptionFlow(paragraph, options),
      // Body flow: an empty-cache page field paints a placeholder finalize substitutes per page.
      bodyPageFields: context.bodyPageFields,
      refFields,
      displayMode: context.displayMode,
      revisionAuthorFilter: authorFilter,
      ...inlineDrawingFlow(options.inlineDrawingLayout, context.hostedStory),
      ...framedParagraphFlow(entry.frame !== undefined),
      contentLeft,
      contentRight,
      ...(place ? bodyParagraphPlacementFlow(place) : undefined),
    },
  };
}
