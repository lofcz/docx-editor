// How a body paragraph breaks into lines, apart from the page it stands on.
//
// The story flow and the update of one text box ask here with the same inputs, so a line never
// depends on which of them asked.

import {
  bodyContentBounds,
  bodyParagraphPlacementFlow,
  hidesEmptyLine,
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
import { styleSeparatorRanges } from '../style-separator-group.ts';
import type { HostedStoryFlowDeps } from '../table-flow-deps.ts';
import { tocLinkRangesOf } from '../toc-link-formatting.ts';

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

/** The flow options that all paragraphs of a section have in common, made once for its context. */
function sharedFlowOf(context: ParagraphLinesContext): SharedFlow {
  let shared = sharedFlows.get(context);
  if (!shared) sharedFlows.set(context, (shared = sharedFlow(context)));
  return shared;
}

function sharedFlow({
  options,
  bodyPageFields,
  refFields,
  displayMode,
  authorFilter,
  hostedStory,
}: ParagraphLinesContext) {
  return {
    columnBreaksEndColumns: true,
    projectLink: options.projectLink,
    projectFieldLink: options.projectFieldLink,
    showFieldCodes: options.showFieldCodes,
    documentProperties: options.documentProperties,
    noteMarks: options.noteMarks,
    // Body flow: an empty-cache page field paints a placeholder finalize substitutes per page.
    bodyPageFields,
    refFields,
    displayMode,
    revisionAuthorFilter: authorFilter,
    ...inlineDrawingFlow(options.inlineDrawingLayout, hostedStory),
  };
}
type SharedFlow = ReturnType<typeof sharedFlow>;
const sharedFlows = new WeakMap<ParagraphLinesContext, SharedFlow>();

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
  const { options } = context;
  const { paragraph, indent, available } = entry;
  const { contentLeft, contentRight } = bodyContentBounds(indent, available, columnWidth);
  const slot = context.firstLineSlotOf(entry);
  const isFramed = entry.frame !== undefined;
  const flow = {
    ...sharedFlowOf(context),
    firstLineOffset: slot.firstLineOffset,
    firstLineMinimumBaseline: slot.firstLineMinimumBaseline,
    firstLineMarkerAscent: slot.firstLineMarkerAscent,
    firstLineMarkerDescent: slot.firstLineMarkerDescent,
    firstLineMarkerEffectRoom: slot.firstLineMarkerEffectRoom,
    firstLineMarkerCenter: slot.firstLineMarkerCenter,
    listMarkerRoom: slot.listMarkerRoom,
    firstLineAfterLeadingBreaks: slot.firstLineAfterLeadingBreaks,
    startOffset,
    marginExtent: { left: 0, right: indent.left + available + indent.right },
    suppressEmptyPlaceholderLine: hidesEmptyLine(paragraph.id, options) || undefined,
    fieldCodeRanges: styleSeparatorRanges(paragraph, options.fieldCodeRanges),
    tocLinkStyleRanges: tocLinkRangesOf(paragraph, options.tocLinkStyleRanges),
    // Line placement clips the inline pictures of an ordinary paragraph to the sheet later, while
    // a text frame keeps the clip of the flow. A manual page break in a frame counts as absent, so
    // the frame stays on its page.
    pageBreaksIgnored: isFramed ? (true as const) : undefined,
    deferInlineDrawingHorizontalClip: isFramed ? undefined : true,
    contentLeft,
    contentRight,
  };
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
    flow: place ? { ...flow, ...bodyParagraphPlacementFlow(place) } : flow,
  };
}
