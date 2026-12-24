import { repeatedParagraphLines } from './paragraph-repeat.ts';
import { storePendingLines } from './paragraph-break-cache-store.ts';
import { paragraphAlignment } from './paragraph-alignment.ts';
import { centersLineRuns } from './run-vertical-alignment.ts';
import { paragraphIsRtl } from './rtl-paragraph.ts';
/** Internal contract shared by body flow and bounded/table stories. */
import type { OoxmlNode, OoxmlProperty } from '@docx-editor.dev/core/store';
import { withSectionMarkTail } from './section-mark-tail.ts';
import type { FieldPageContext } from './field-projection.ts';
import { rememberLayoutProperties, type ParagraphLayoutCache } from './layout-cache.ts';
import { breakParagraph, type ParagraphFlowOptions, type PendingLine } from './paragraph-flow.ts';
import type { TocParagraphFlowOptions } from './paragraph-flow-options.ts';
import {
  tabStopsFingerprint,
  withDefaultTabInterval,
  type ResolvedTabStops,
} from './paragraph-tabs.ts';
import type { TextMeasurer } from './semantic-records.ts';
import {
  cascadeRunProperties,
  type ParagraphLayoutInputs,
  type StyleCascadeTable,
} from './style-cascade.ts';
import { resolveCjkTypography } from './cjk-typography.ts';
import {
  compatibilityModeClass,
  hasCompatibilityRule,
  type CompatibilityModeClass,
} from './compatibility/compatibility-rules.ts';
import { holdsOnlyColumnBreak } from './body-flow-helpers.ts';
import { resolveSpaceShrinkRule } from './space-shrink-rule.ts';
import { paragraphHyphenation } from './hyphenation/automatic-hyphen-break.ts';

/**
 * External values can change while the source paragraph retains its identity.
 * Lists move first-line text; hosted lists remeasure inline textbox stories; REF values
 * change projected text. Empty optional tokens keep the historical key shape, while
 * an existing list still contributes its property even when its token is empty.
 */
export interface ParagraphBreakDependencies {
  readonly listToken: string | undefined;
  readonly hostedListToken: string;
  readonly refToken: string;
}

/**
 * Keep measured tab stops and their key dependency together. The default interval comes
 * from settings.xml, outside the paragraph cascade. Property order is deliberate.
 */
export function prepareParagraphBreakInputs(
  inputs: ParagraphLayoutInputs,
  defaultTabStopPt: number | undefined,
  dependencies: ParagraphBreakDependencies
): BreakInputs {
  const { listToken, hostedListToken, refToken } = dependencies;
  if (inputs.listItem || listToken !== undefined || hostedListToken || refToken)
    return breakInputsOf(inputs, defaultTabStopPt, dependencies);
  // Paragraphs with the same formatting have the same lists (`paragraph-style-base.ts`), so they
  // share the answer, and the part of their keys that it gives.
  const { indent } = inputs;
  const from = [
    inputs.inheritedRunProperties,
    inputs.markRunProperties,
    inputs.tabStops,
    inputs.lineSpacing.gridPitch,
    defaultTabStopPt,
    indent.left,
    indent.right,
    indent.hanging,
    indent.firstLine,
  ];
  const known = sharedBreakInputs.get(inputs.props);
  if (known?.from.every((value, at) => value === from[at])) return known.inputs;
  const value = breakInputsOf(inputs, defaultTabStopPt, dependencies);
  rememberLayoutProperties(value.properties);
  sharedBreakInputs.set(inputs.props, { from, inputs: value });
  return value;
}

interface BreakInputs {
  readonly tabStops: ResolvedTabStops;
  readonly properties: readonly OoxmlProperty[];
}

/** By the list of the paragraph's properties: its last answer, and all that it was made from. */
const sharedBreakInputs = new WeakMap<
  readonly OoxmlProperty[],
  { readonly from: readonly unknown[]; readonly inputs: BreakInputs }
>();

function breakInputsOf(
  inputs: ParagraphLayoutInputs,
  defaultTabStopPt: number | undefined,
  dependencies: ParagraphBreakDependencies
): BreakInputs {
  let tabStops = withDefaultTabInterval(inputs.tabStops, defaultTabStopPt);
  // A `num` stop in a paragraph with no list number is an ordinary left stop.
  if (!inputs.listItem && tabStops.stops.some((stop) => stop.numberingOnly)) {
    tabStops = {
      ...tabStops,
      stops: tabStops.stops.map(({ numberingOnly: _num, ...stop }) => stop),
    };
  }
  // A hanging paragraph has an implied left tab at its text origin (`w:ind`, ECMA-376 Part 1
  // 17.3.1.12), also when a negative indent puts that origin left of the margin. An authored
  // stop at that position takes precedence; later custom stops must not swallow this tab.
  // It stays marked as implied: the numbering suffix places the indent by its own rule.
  // Stops count from the leading margin, which is the right one in a right-to-left paragraph.
  const { hanging, firstLine } = inputs.indent;
  const leading = paragraphIsRtl(inputs.props) ? inputs.indent.right : inputs.indent.left;
  if (
    (hanging > 0 || firstLine < 0) &&
    leading !== 0 &&
    !tabStops.stops.some((stop) => stop.positionPt === leading && !stop.numberingOnly)
  ) {
    tabStops = {
      ...tabStops,
      stops: [
        ...tabStops.stops,
        { positionPt: leading, alignment: 'left' as const, implied: true as const },
      ].sort((a, b) => a.positionPt - b.positionPt),
    };
  }
  const token =
    tabStops === inputs.tabStops ? inputs.tabStopsCacheToken : tabStopsFingerprint(tabStops);
  return {
    tabStops,
    properties: [
      ...inputs.props,
      ...inputs.inheritedRunProperties,
      ...inputs.markRunProperties,
      { localName: 'tabStops', attributes: { token } },
      // The line grid comes from the SECTION, not the paragraph, so its props cannot name it.
      ...(inputs.lineSpacing.gridPitch !== undefined
        ? [{ localName: 'lineGrid', attributes: { pitch: String(inputs.lineSpacing.gridPitch) } }]
        : []),
      ...(dependencies.listToken !== undefined
        ? [{ localName: 'list', attributes: { token: dependencies.listToken } }]
        : []),
      ...(dependencies.hostedListToken
        ? [{ localName: 'txbxList', attributes: { token: dependencies.hostedListToken } }]
        : []),
      ...(dependencies.refToken
        ? [{ localName: 'refFields', attributes: { token: dependencies.refToken } }]
        : []),
    ],
  };
}

/**
 * Placement key adapters preserve the existing body suffix and cell key framing.
 * Both consume the same paragraph-start Y precision. Body keys retain their original
 * string on the ordinary path, including for key retention and cached string hashes.
 * Y matters because exclusions remain page-content bands: identical content can cross
 * a float at one position and clear it at another. NUL-framed suffixes cannot be forged
 * by XML text, which cannot contain U+0000.
 */
export function positionedParagraphExclusionToken(
  exclusionToken: string,
  paragraphStartY: number
): string {
  return exclusionToken ? `${paragraphStartY.toFixed(3)}|${exclusionToken}` : '';
}

/** Named internal boundary; the exported positional breakParagraph API remains compatible. */
export interface ParagraphBreakRequest {
  /** Body projection input independent of a link target. Omitted in cell flows. */
  readonly bodyLineUnit?: number | null;
  readonly paragraph: OoxmlNode;
  readonly paragraphId: string;
  readonly indentLeft: number;
  readonly available: number;
  readonly measurer: TextMeasurer;
  readonly cache: ParagraphLayoutCache<readonly PendingLine[]> | undefined;
  readonly cacheKey: string | null;
  readonly formatting: {
    readonly props: readonly OoxmlProperty[];
    readonly inheritedRunProperties: readonly OoxmlProperty[];
    readonly markRunProperties: readonly OoxmlProperty[];
    readonly lineSpacing: ParagraphLayoutInputs['lineSpacing'];
  };
  readonly producer: string;
  readonly compatibilityMode?: number;
  readonly styleCascade: StyleCascadeTable | undefined;
  readonly tabStops: ResolvedTabStops;
  readonly pageContext?: FieldPageContext;
  readonly flow: Omit<
    ParagraphFlowOptions,
    'lineSpacing' | 'typography' | 'equationCacheToken' | 'themeFonts' | 'markRunProperties'
  > &
    Pick<TocParagraphFlowOptions, 'tocLinkStyleRanges'>;
}

let measuredParagraphs: string[] | null = null;

/**
 * @internal The id of each paragraph a body or cell flow broke into lines because no cached
 * break served it, in order, for tests that must see which paragraphs a pass measured again.
 */
export function measuredParagraphTestRecorder(): {
  readonly paragraphIds: readonly string[];
  dispose(): void;
} {
  const paragraphIds: string[] = [];
  measuredParagraphs = paragraphIds;
  return {
    paragraphIds,
    dispose() {
      if (measuredParagraphs === paragraphIds) measuredParagraphs = null;
    },
  };
}

/** @internal No kept break served the paragraph, so its lines are broken now. */
export function noteMeasuredParagraph(id: string): void {
  measuredParagraphs?.push(id);
}

/** Build placement-dependent flow options only when the measured break is absent. */
export function breakPreparedParagraphLazily(
  cache: ParagraphLayoutCache<readonly PendingLine[]> | undefined,
  cacheKey: string | null,
  prepare: () => Omit<ParagraphBreakRequest, 'cache' | 'cacheKey'>,
  reuse?: () => readonly PendingLine[] | undefined
): readonly PendingLine[] {
  const cached = cache && cacheKey !== null ? cache.get(cacheKey) : undefined;
  if (cached) return cached;
  const reused = reuse?.();
  if (reused) return reused;
  const request = prepare();
  if (cache && cacheKey !== null) {
    const repeated = repeatedParagraphLines(cache, cacheKey, request);
    if (repeated) {
      cache.set(cacheKey, repeated);
      return repeated;
    }
  }
  noteMeasuredParagraph(request.paragraphId);
  const lines = breakPreparedParagraph({ ...request, cache: undefined, cacheKey: null });
  // Preserve the breaker's snapshot ownership and single lookup on a cache miss. The caller
  // takes the snapshot the cache holds, which is what every later pass reads back.
  return storePendingLines(cache, cacheKey, lines);
}

/**
 * Legacy modes: a column break that opens a body paragraph leaves no line in the column it
 * ends. The line that holds only the break stays, for the caret, but takes no height there.
 */
function withOpeningColumnBreakCollapsed(lines: readonly PendingLine[]): readonly PendingLine[] {
  const first = lines[0];
  if (!first || first.start !== 0 || !holdsOnlyColumnBreak(first)) return lines;
  const { characterFillBand: _band, effectRise: _rise, effectDepth: _depth, ...collapsed } = first;
  return [
    { ...collapsed, height: 0, baseline: 0, leading: 0, trailingSpacing: 0 },
    ...lines.slice(1),
  ];
}

export function breakPreparedParagraph(request: ParagraphBreakRequest): readonly PendingLine[] {
  const lines = withSectionMarkTail(request.paragraph, breakPreparedParagraphLines(request));
  return request.flow.columnBreaksEndColumns &&
    hasCompatibilityRule(request.compatibilityMode, 'openingColumnBreakTakesNoLine')
    ? withOpeningColumnBreakCollapsed(lines)
    : lines;
}

/** What the mode of the document decides about every line, as flow options. */
function flowRulesOf(mode: number | undefined) {
  return Object.freeze({
    leftTabsPastMargin: hasCompatibilityRule(mode, 'leftTabStopsPastMargin'),
    alignedTabsPastIndent: hasCompatibilityRule(mode, 'alignedTabStopsPastIndent'),
    edgeStopKeepsTrailingTabs: hasCompatibilityRule(mode, 'edgeStopKeepsTrailingTabs'),
    customStopPastMarginOpensLine: hasCompatibilityRule(mode, 'customStopPastMarginOpensLine'),
    inlineObjectsBesideFloats: hasCompatibilityRule(mode, 'inlineObjectStaysBesideFloat'),
    largestWrapTieLeft: hasCompatibilityRule(mode, 'largestWrapTieLeft'),
    koreanHangingLineFills: hasCompatibilityRule(mode, 'koreanHangingLineFills'),
  });
}

/** One answer for each class of modes: the rules read nothing else. */
const flowRules = new Map<CompatibilityModeClass, ReturnType<typeof flowRulesOf>>();
function compatibilityFlowRules(mode: number | undefined): ReturnType<typeof flowRulesOf> {
  const kind = compatibilityModeClass(mode);
  let rules = flowRules.get(kind);
  if (!rules) flowRules.set(kind, (rules = flowRulesOf(mode)));
  return rules;
}

function breakPreparedParagraphLines(request: ParagraphBreakRequest): readonly PendingLine[] {
  const { formatting, styleCascade } = request;
  const justified = paragraphAlignment(formatting.props) === 'both';
  const rules = compatibilityFlowRules(request.compatibilityMode);
  return breakParagraph(
    request.paragraph,
    request.paragraphId,
    request.indentLeft,
    request.available,
    request.measurer,
    request.cache,
    request.cacheKey,
    formatting.inheritedRunProperties,
    request.tabStops,
    request.pageContext,
    styleCascade
      ? (inherited, direct) => cascadeRunProperties(inherited, direct, styleCascade)
      : undefined,
    // One copy, and then plain keys: a spread behind other keys, also of nothing, is a call of its
    // own, and this runs for each paragraph.
    {
      ...request.flow,
      paragraphRtl: paragraphIsRtl(formatting.props),
      spaceShrink: resolveSpaceShrinkRule(
        request.compatibilityMode,
        formatting.props,
        styleCascade?.typography
      ),
      hyphenation: paragraphHyphenation(styleCascade, formatting.props),
      leftTabsPastMargin: rules.leftTabsPastMargin,
      alignedTabsPastIndent: rules.alignedTabsPastIndent,
      edgeStopKeepsTrailingTabs: rules.edgeStopKeepsTrailingTabs,
      customStopPastMarginOpensLine: rules.customStopPastMarginOpensLine,
      inlineObjectsBesideFloats: rules.inlineObjectsBesideFloats,
      largestWrapTieLeft: rules.largestWrapTieLeft,
      koreanHangingLineFills: rules.koreanHangingLineFills,
      centersLineRuns: centersLineRuns(formatting.props) || request.flow.centersLineRuns,
      cjkPunctuationFit: justified,
      justified,
      lineSpacing:
        formatting.lineSpacing.rule === 'auto' &&
        formatting.lineSpacing.value > 240 &&
        hasCompatibilityRule(request.compatibilityMode, 'wrapIgnoresMultipleSpacingExtra')
          ? { ...formatting.lineSpacing, wrapsContentOnly: true }
          : formatting.lineSpacing,
      typography: resolveCjkTypography(
        formatting.props,
        styleCascade?.typography,
        formatting.markRunProperties,
        request.flow?.cellAnchorScope?.inTableCell
      ),
      equationCacheToken: request.producer,
      themeFonts: styleCascade?.themeFonts,
      markRunProperties: formatting.markRunProperties,
      pageBreakMarkOnNextPage:
        styleCascade?.pageBreakMarkOnNextPage || request.flow.pageBreakMarkOnNextPage,
    }
  );
}
