// What the paper pages of a live surface need from it: how it measures text and how it paints.

import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';
import type { ParagraphLayoutCache } from '../layout/layout-cache.ts';
import type { PendingLine } from '../layout/pending-line.ts';
import type { ReviewDisplayMode } from '../layout/revision-projection.ts';
import type { TextMeasurer } from '../layout/semantic-records.ts';
import type { ResolvedRevisionMarkup } from '../contracts/revision-markup.ts';
import type { PaintImageUrlPort, PaintOptions } from '../output/semantic-paint.ts';
import type { ImageDecodePort } from '../store/package/image-resources.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import type { PaginatedSurfaceOptions } from './paginated-surface-options.ts';

/** Live answers: fonts, the review view and the zoom change while the surface is open. */
export interface PaperSource {
  readonly session: TreeDocxSessionView;
  /** The surface's live options: its painted fonts. */
  readonly options: () => Pick<
    PaginatedSurfaceOptions,
    | 'fontAlias'
    | 'defaultFontFamily'
    | 'paintedFonts'
    | 'fontsPending'
    | 'paragraphAppearance'
    | 'fieldDate'
  >;
  readonly measurer: () => TextMeasurer;
  /** Names the measurer; it changes when a font loads. */
  readonly producer: () => string;
  readonly paragraphCache: ParagraphLayoutCache<readonly PendingLine[]>;
  readonly decodePort: ImageDecodePort;
  readonly displayMode: () => ReviewDisplayMode;
  readonly revisionMarkup: () => ResolvedRevisionMarkup;
  readonly authorSlots: () => ReadonlyMap<string, number>;
  /** Object URLs for the pictures of the layout on screen. */
  readonly imageUrlPort: PaintImageUrlPort | null;
  /** How the surface paints, beside its fonts. */
  readonly paint: () => PaintOptions;
}

const sources = new WeakMap<PaginatedSurface, PaperSource>();

export function registerPaperSource(surface: PaginatedSurface, source: PaperSource): void {
  sources.set(surface, source);
}

export function paperSourceOf(surface: PaginatedSurface): PaperSource | undefined {
  return sources.get(surface);
}
