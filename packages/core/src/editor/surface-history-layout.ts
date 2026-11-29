import type { LayoutScope } from '../layout/layout-scheduler.ts';
import { snapshotLayoutSession } from '../layout/layout-session-snapshot.ts';
import type { LayoutSession } from '../layout/layout-session.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import { DEPENDENCY_KEY_IDS } from '../store/registry/frozen-ids.ts';

/** A story edit can restore every canonical part in a new package wrapper. */
function sameParts(a: OoxmlPackage, b: OoxmlPackage): boolean {
  if (a === b) return true;
  if (
    a.mainDocumentPart !== b.mainDocumentPart ||
    a.parts.get(a.mainDocumentPart) !== b.parts.get(b.mainDocumentPart) ||
    a.partBytes !== b.partBytes ||
    a.relationships !== b.relationships ||
    a.externalTargets !== b.externalTargets ||
    a.contentTypes !== b.contentTypes ||
    a.parts.size !== b.parts.size
  )
    return false;
  for (const [name, part] of a.parts) if (b.parts.get(name) !== part) return false;
  return true;
}

type Checkpoint = { pkg: OoxmlPackage; owner: LayoutSession; restore(): void };

/** Keep one completed view for a return through document history. */
export class SurfaceHistoryLayout {
  private preceding?: WeakRef<Checkpoint>;
  private moving = false;

  constructor(owner: LayoutSession, initial: OoxmlPackage, settled: boolean) {
    if (settled) this.remember(initial, owner);
  }

  private remember(pkg: OoxmlPackage, owner: LayoutSession): void {
    this.preceding = new WeakRef({ pkg, owner, restore: snapshotLayoutSession(owner) });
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
    publishedRevision: number
  ): void {
    const keys = scope.dependencyKeys;
    const onlyStoryChanged =
      keys.size === 0 || (keys.size === 1 && keys.has(DEPENDENCY_KEY_IDS.story));
    // A view or resource change can keep all the same parts. Its old flow must expire.
    if (
      !settled ||
      !onlyStoryChanged ||
      scope.impact === 'global' ||
      owner.previous?.revision !== publishedRevision ||
      scope.revision !== publishedRevision + 1 ||
      prior.parts.get(prior.mainDocumentPart) === next.parts.get(next.mainDocumentPart)
    ) {
      this.preceding = undefined;
      return;
    }
    // Ordinary typing can span several revisions in a single undo group.
    if (!this.moving) return;
    const saved = this.preceding?.deref();
    this.remember(prior, owner);
    if (saved?.owner === owner && sameParts(saved.pkg, next)) {
      const fullPasses = owner.stats.fullPasses;
      saved.restore();
      owner.stats = { ...owner.stats, fullPasses };
    }
  }
}
