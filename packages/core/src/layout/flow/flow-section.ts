// The door from today's driver to the page flow: a section that the flow can lay out goes through
// here, and the driver publishes its pages. It goes with the driver.

import type { BlockLayoutResult } from '../column-balance-layout.ts';
import { clipInlineDrawingToBodyBand, columnPaperClip } from '../drawing-layout.ts';
import { summarizeFlushedPage } from '../field-projection.ts';
import { carryLayoutReadCaches } from '../layout-read-caches.ts';
import type { LayoutSession } from '../layout-session.ts';
import { markBodyOnlyPages } from '../previous-body-pages.ts';
import type { ResolvedSectionColumns } from '../section-columns.ts';
import type { PageShell } from '../section-page-furniture.ts';
import type { LayoutBox, PageRecord, SemanticLayout } from '../semantic-records.ts';
import { collapsingSpaceAfter } from '../style-cascade.ts';
import type { LegacyFlowFeature } from './legacy-routes.ts';
import { SectionFlow, type SectionPass } from './section-flow.ts';
import { legacyFeatureOf, type RoutedSection } from './section-route.ts';

type FlowedSection = Omit<BlockLayoutResult, 'overflowShellAt'>;

interface DrivenSection extends Omit<SectionPass, 'rules' | 'page' | 'drawings'> {
  readonly routed: RoutedSection;
  shellOf(page: number): PageShell;
  clipOf(page: number): LayoutBox;
  readonly columns: ResolvedSectionColumns;
  readonly revision: number;
  readonly lineCounterStart: number;
}

/** Sections by the feature that kept them on today's driver, and those that the flow laid out. */
export const flowRoutes = new Map<LegacyFlowFeature | 'flow', number>();
const count = (route: LegacyFlowFeature | 'flow'): void =>
  void flowRoutes.set(route, (flowRoutes.get(route) ?? 0) + 1);

/** The pages of a section from the page flow, or null when it needs today's driver. */
export function flowSection(
  session: LayoutSession | undefined,
  section: DrivenSection
): FlowedSection | null {
  const { routed, context, columns, heightOf, shellOf, clipOf, revision } = section;
  const { options } = routed;
  if (options.comparedDriver) return null;
  const legacy = legacyFeatureOf(routed);
  if (legacy) {
    count(legacy);
    if (session) session.flow = null;
    return null;
  }
  const { styleCascade } = context;
  const flow = session?.flow ?? new SectionFlow();
  if (session) session.flow = flow;
  const before = flow.pages;
  const made = flow.update({
    ...section,
    rules: {
      compatibilityMode: options.compatibilityMode,
      spacesAddUp: styleCascade?.fixedParagraphSpacing === true,
      markFollowsPageBreak: styleCascade?.pageBreakMarkOnNextPage === true,
    },
    page: (index, fragments): PageRecord => ({
      ...shellOf(index),
      fragments,
      hasBodyPageFields: summarizeFlushedPage(fragments, 0).hasBodyPageFields,
    }),
    drawings: (page) => ({
      clipDrawing: (drawing) =>
        clipInlineDrawingToBodyBand(
          drawing,
          columnPaperClip(clipOf(page), columns, 0),
          heightOf(page)
        ),
      pageClip: () => clipOf(page),
    }),
  });
  if (!made) {
    count(flow.refused!);
    return null;
  }
  // The driver published the pages of the last pass with their fields and controls filled in.
  const published = before.length > 0 && !session?.multi ? session?.previous?.pages : undefined;
  const pages =
    published && made === before && published.length === made.length
      ? published
      : made.map((page, at) => (page === before[at] && published?.[at]) || page);
  count('flow');
  markBodyOnlyPages(pages);
  const layout: SemanticLayout = {
    revision,
    pages,
    ...(options.displayMode ? { displayMode: options.displayMode } : {}),
  };
  const last = pages.at(-1)?.fragments.at(-1);
  const endCursorY = last ? last.box.y + last.box.height : 0;
  const after = last?.kind === 'paragraph' ? last.spacing.after : 0;
  const end = {
    endCursorY,
    endSpaceAfter: collapsingSpaceAfter(after, styleCascade),
    endsOpenPage: true,
  };
  if (session) {
    if (session.previous) carryLayoutReadCaches(session.previous, layout);
    // Today's driver must not go on from its own state after the flow laid the section out.
    Object.assign(session, end, {
      previous: layout,
      checkpoints: [],
      keys: [],
      context: '',
      startLineCounter: section.lineCounterStart,
      endLineCounter: section.lineCounterStart,
      parityDependent: false,
      stats: {
        placed: flow.placed,
        total: section.prepared.length,
        reusedPages: flow.kept,
        fullPasses: session.stats.fullPasses + (flow.kept === 0 && flow.filled > 0 ? 1 : 0),
      },
    });
  }
  return { ...end, layout, pages, lineCounter: section.lineCounterStart };
}
