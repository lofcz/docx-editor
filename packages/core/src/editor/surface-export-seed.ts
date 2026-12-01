import type { TreeDocxSessionView } from '../binding/tree-session-contract.ts';
import {
  DEFAULT_REVISION_MARKUP,
  type ResolvedRevisionMarkup,
} from '../contracts/revision-markup.ts';
import type { ParagraphLayoutCache } from '../layout/layout-cache.ts';
import {
  packageMayHaveRevisionSites,
  registerLiveSurfaceExportSeed,
} from '../layout/live-surface-export-seed.ts';
import type { PendingLine } from '../layout/pending-line.ts';
import {
  revisionFilterSelects,
  type RevisionAuthorFilter,
  type RevisionDisplayMode,
} from '../layout/revision-projection.ts';
import type { SemanticLayout, TextMeasurer } from '../layout/semantic-records.ts';

export interface SurfaceExportSeedAccessors {
  readonly session: TreeDocxSessionView;
  readonly layoutCache: ParagraphLayoutCache<readonly PendingLine[]>;
  readonly isDestroyed: () => boolean;
  readonly currentLayout: () => SemanticLayout | null;
  readonly isSettled: () => boolean;
  readonly isPlainMode: () => boolean;
  readonly displayMode: () => RevisionDisplayMode;
  readonly revisionFilter: () => RevisionAuthorFilter | undefined;
  readonly revisionMarkup: () => ResolvedRevisionMarkup;
  readonly measurer: () => TextMeasurer;
  readonly producer: () => string;
  readonly hasCustomMeasurerOrProjection: () => boolean;
}

export function attachSurfaceExportSeed(access: SurfaceExportSeedAccessors): () => void {
  return registerLiveSurfaceExportSeed(access.session, {
    settledLayoutFor(pkg, mode) {
      const layout = access.currentLayout();
      if (access.isDestroyed() || !layout) return null;
      if (access.session.currentPackage() !== pkg) return null;
      if (!access.isSettled() || !access.isPlainMode()) return null;
      if (access.hasCustomMeasurerOrProjection()) return null;
      if (layout.revision !== access.session.packageRevision()) return null;
      const filter = access.revisionFilter();
      const hasRevisionSites = packageMayHaveRevisionSites(pkg);
      if (hasRevisionSites) {
        if (access.displayMode() !== mode) return null;
        if (revisionFilterSelects(filter) || access.revisionMarkup() !== DEFAULT_REVISION_MARKUP) {
          return null;
        }
      }
      return layout;
    },
    warmCacheFor() {
      if (access.isDestroyed() || !access.isPlainMode() || access.hasCustomMeasurerOrProjection()) {
        return null;
      }
      return {
        measurer: access.measurer(),
        producer: access.producer(),
        displayMode: access.displayMode(),
        revisionAuthorFilter: access.revisionFilter(),
        paragraphCache: access.layoutCache,
      };
    },
  });
}
