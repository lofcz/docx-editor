import type { LayoutScope } from '../layout/layout-scheduler.ts';
import { snapshotLayoutSession } from '../layout/layout-session-snapshot.ts';
import type { LayoutSession } from '../layout/layout-session.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { DEPENDENCY_KEY_IDS } from '../store/registry/frozen-ids.ts';

type OoxmlPart = NonNullable<ReturnType<OoxmlPackage['parts']['get']>>;

interface PackageEnvelope {
  readonly mainDocumentPart: string;
  readonly partBytes: OoxmlPackage['partBytes'];
  readonly relationships: OoxmlPackage['relationships'];
  readonly externalTargets: OoxmlPackage['externalTargets'];
  readonly contentTypes: OoxmlPackage['contentTypes'];
  readonly otherParts: ReadonlyMap<string, OoxmlPart>;
}

function captureEnvelope(pkg: OoxmlPackage): PackageEnvelope {
  const otherParts = new Map<string, OoxmlPart>();
  for (const [name, part] of pkg.parts) {
    if (name !== pkg.mainDocumentPart) otherParts.set(name, part);
  }
  return {
    mainDocumentPart: pkg.mainDocumentPart,
    partBytes: pkg.partBytes,
    relationships: pkg.relationships,
    externalTargets: pkg.externalTargets,
    contentTypes: pkg.contentTypes,
    otherParts,
  };
}

/** A story edit can restore every canonical part in a new package wrapper. */
function matchesEnvelope(saved: PackageEnvelope, next: OoxmlPackage): boolean {
  if (
    saved.mainDocumentPart !== next.mainDocumentPart ||
    saved.partBytes !== next.partBytes ||
    saved.relationships !== next.relationships ||
    saved.externalTargets !== next.externalTargets ||
    saved.contentTypes !== next.contentTypes ||
    saved.otherParts.size + 1 !== next.parts.size
  )
    return false;
  for (const [name, part] of saved.otherParts) {
    if (next.parts.get(name) !== part) return false;
  }
  return true;
}

type Checkpoint = {
  readonly envelope: PackageEnvelope;
  readonly owner: LayoutSession;
  readonly restore: () => void;
};

/**
 * Keep completed layout snapshots keyed weakly by canonical main part so undo and redo
 * survive garbage collection while automatically releasing evicted history states.
 */
export class SurfaceHistoryLayout {
  private checkpoints = new WeakMap<OoxmlPart, Checkpoint>();
  private moving = false;

  constructor(owner: LayoutSession, initial: OoxmlPackage, settled: boolean) {
    if (settled) this.remember(initial, owner);
  }

  private remember(pkg: OoxmlPackage, owner: LayoutSession): void {
    const part = pkg.parts.get(pkg.mainDocumentPart);
    if (!part) return;
    this.checkpoints.set(part, {
      envelope: captureEnvelope(pkg),
      owner,
      restore: snapshotLayoutSession(owner),
    });
  }

  step(action: () => void): void {
    const wasMoving = this.moving;
    this.moving = true;
    try {
      action();
    } finally {
      this.moving = wasMoving;
    }
  }

  beforeLayout(
    owner: LayoutSession,
    scope: LayoutScope,
    settled: boolean,
    prior: OoxmlPackage,
    next: OoxmlPackage,
    publishedRevision: number,
    /** The session still describes an earlier text of a paragraph (`layout/kept-pages.ts`). */
    lagging = false
  ): void {
    const keys = scope.dependencyKeys;
    const onlyStoryChanged =
      keys.size === 0 || (keys.size === 1 && keys.has(DEPENDENCY_KEY_IDS.story));
    // A view or resource change can keep all the same parts. Its old flow must expire.
    if (
      !settled ||
      !onlyStoryChanged ||
      scope.impact === 'global' ||
      (!lagging && owner.previous?.revision !== publishedRevision) ||
      scope.revision !== publishedRevision + 1 ||
      prior.parts.get(prior.mainDocumentPart) === next.parts.get(next.mainDocumentPart)
    ) {
      this.checkpoints = new WeakMap();
      return;
    }
    // Such a session is no snapshot of the prior part. The snapshots of other parts stay.
    if (!this.moving) {
      if (!lagging) this.remember(prior, owner);
      return;
    }
    const nextPart = next.parts.get(next.mainDocumentPart);
    const saved = nextPart ? this.checkpoints.get(nextPart) : undefined;
    if (!lagging) this.remember(prior, owner);
    if (saved && saved.owner === owner && matchesEnvelope(saved.envelope, next)) {
      const fullPasses = owner.stats.fullPasses;
      saved.restore();
      owner.stats = { ...owner.stats, fullPasses };
    }
  }
}
