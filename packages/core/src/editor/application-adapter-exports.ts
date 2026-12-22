// The part of the editor entry that an application adapter builds on: native blocks and widgets
// in the page, undo steps that hold its own writes, and the ribbon.

export type { SurfaceBlockReservations } from './surface-block-reservations.ts';
export type {
  SurfaceContentControlCollapse,
  ConfigureInitialBlockView,
  CollapsedContentControl,
  ContentControlCollapseResult,
  ContentControlCollapsePlaceholder,
  ContentControlCollapseTarget,
} from './surface-content-control-collapse.ts';
export type { BlockInset } from '../layout/block-reservations.ts';
// Frames that let an application adapter extend one explicit undo step with native writes.
export { beginHistoryGroupFrames, type HistoryGroupFrames } from './editor-history-group-frames.ts';
export type {
  PreserveParagraphRoots,
  SurfacePaintObserver,
  SurfacePaintFrame,
} from './surface-paint-observer.ts';
export type {
  InlineWidgetMetrics,
  InlineWidgetMetricsProvider,
  InlineWidgetRequest,
} from '../contracts/inline-widget-metrics.ts';
export type { InlineWidgetSpanRecord } from '../layout/inline-widget-layout.ts';
export type { SurfaceHostOverlay } from './surface-host-overlays.ts';
export { textboxPresenceLayout } from './textbox-presence-layout.ts';
export type { SurfaceOverlayFrame, SurfaceOverlayPainter } from './surface-overlay-sheet.ts';

export {
  setSurfaceInlineWidgetMetrics,
  type InlineWidgetMetricsSnapshot,
} from './surface-inline-widget-metrics.ts';
export {
  isRibbonTableCommand,
  ribbonSelection,
  revealRibbonTab,
  ribbonGroups,
  ribbonBands,
  ribbonKeyTab,
  ribbonTableCommands,
  ribbonTabs,
  type RibbonGroup,
  type RibbonSlot,
  type RibbonTab,
  type RibbonTabControls,
} from './ribbon.ts';
export type {
  ContentTypeIndex,
  OoxmlExternalTarget,
  RelationshipRecord,
  TargetMode,
  OoxmlPackage,
  ContentControlKind,
  ParagraphAppearanceContribution,
  ParagraphAppearanceContext,
  ParagraphAppearanceControl,
  ParagraphAppearanceDefaults,
  RevisionIdReservation,
  RevisionIdReservationSource,
} from '../contracts/modules.ts';
