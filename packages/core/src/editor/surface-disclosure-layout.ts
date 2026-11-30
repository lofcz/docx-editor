import type { CollapsedContentControl } from '../contracts/content-control-collapse.ts';
import type { LayoutScope } from '../layout/layout-scheduler.ts';
import { snapshotLayoutSession } from '../layout/layout-session-snapshot.ts';
import type { LayoutSession } from '../layout/layout-session.ts';

type Folds = readonly CollapsedContentControl[];

const MAX_FOLD_SNAPSHOTS = 6;

function foldSignature(folds: Folds): string {
  if (!folds.length) return '';
  return [...folds]
    .sort((a, b) => (a.controlId < b.controlId ? -1 : a.controlId > b.controlId ? 1 : 0))
    .map(
      (fold) =>
        `${fold.controlId}:${fold.summaryParagraphId ?? ''}:${fold.placeholderHeightPt ?? ''}`
    )
    .join('\0');
}

interface FoldLayout {
  revision: number;
  signature: string;
  snapshots: Map<string, () => void>;
}

/** Remember recent local disclosure flow checkpoints for repeat toggles on the same revision. */
export function createDisclosureLayoutHistory(readFolds: () => Folds) {
  const histories = new WeakMap<LayoutSession, FoldLayout>();
  return (session: LayoutSession, scope: LayoutScope, settled: boolean) => {
    // The first view of an inline widget can supply its size after disclosure.
    // The next fold can save this newly measured layout, but earlier checkpoints
    // still belong to the old measurements.
    const unchangedDocument =
      settled && !scope.paragraphIds.size && !scope.created.size && !scope.deleted.size;
    if (
      unchangedDocument &&
      scope.dependencyKeys.size === 1 &&
      scope.dependencyKeys.has('inline-widgets') &&
      histories.has(session)
    ) {
      histories.set(session, {
        revision: scope.revision,
        signature: foldSignature(readFolds()),
        snapshots: new Map(),
      });
      return;
    }
    if (
      !unchangedDocument ||
      !scope.dependencyKeys.has('content-control-collapse') ||
      [...scope.dependencyKeys].some(
        (key) => key !== 'content-control-collapse' && key !== 'block-reservations'
      )
    ) {
      histories.delete(session);
      return;
    }
    const signature = foldSignature(readFolds());
    const previous = histories.get(session);
    const sameRevision =
      previous?.revision === scope.revision && session.previous?.revision === scope.revision;
    const snapshots = sameRevision ? previous.snapshots : new Map<string, () => void>();
    if (sameRevision && previous.signature !== signature) {
      snapshots.delete(previous.signature);
      snapshots.set(previous.signature, snapshotLayoutSession(session));
      while (snapshots.size > MAX_FOLD_SNAPSHOTS) {
        const oldest = snapshots.keys().next().value;
        if (oldest !== undefined) snapshots.delete(oldest);
      }
    }
    histories.set(session, { revision: scope.revision, signature, snapshots });
    const saved = snapshots.get(signature);
    if (!saved) return;
    // Promote hit to most-recently-used and restore checkpoints before the normal pass.
    snapshots.delete(signature);
    snapshots.set(signature, saved);
    // The following normal pass still checks current fonts, widget sizes, section geometry,
    // fields and flow keys. Reuse selects a starting checkpoint, not a publishable result.
    const fullPasses = session.stats.fullPasses;
    saved();
    session.stats = { ...session.stats, fullPasses };
  };
}
