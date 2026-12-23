// Internal bridge allowing an incremental export session opened over a live editor's
// `HeadlessDocumentView` to reuse the live surface's already-settled layout (when the
// package has no tracked-change divergence) or read-through its warm paragraph break cache.

import type { HeadlessDocumentView, OoxmlPackage } from '@docx-editor.dev/core/store';
import { resolveHeaderFooterPartsBySection, resolveNotesPart } from '@docx-editor.dev/core/store';
import { mayHaveRevisionSite } from '../store/store/revision-site-candidates.ts';
import type { ParagraphLayoutCache, ParagraphLayoutKey } from './layout-cache.ts';
import { readOnlyBreakCache, registerParagraphCachePeek } from './paragraph-cache-peek.ts';
import type { PendingLine } from './pending-line.ts';
import type { RevisionAuthorFilter, RevisionDisplayMode } from './revision-projection.ts';
import type { SemanticLayout, TextMeasurer } from './semantic-records.ts';

export interface LiveSurfaceWarmCache {
  readonly measurer: TextMeasurer;
  readonly producer: string;
  readonly displayMode: RevisionDisplayMode;
  readonly revisionAuthorFilter: RevisionAuthorFilter | undefined;
  readonly paragraphCache: ParagraphLayoutCache<readonly PendingLine[]>;
}

export interface LiveSurfaceExportSeed {
  settledLayoutFor(pkg: OoxmlPackage, mode: RevisionDisplayMode): SemanticLayout | null;
  /**
   * The layout on screen as it is, with the host's appearance and dates, or null while something
   * in it belongs to the editor alone.
   */
  paperLayoutFor(pkg: OoxmlPackage): SemanticLayout | null;
  warmCacheFor(): LiveSurfaceWarmCache | null;
}

const liveSurfaceSeeds = new WeakMap<HeadlessDocumentView, LiveSurfaceExportSeed>();

/** Register a live surface as a layout/cache seed for its underlying document view. @internal */
export function registerLiveSurfaceExportSeed(
  view: HeadlessDocumentView,
  seed: LiveSurfaceExportSeed
): () => void {
  liveSurfaceSeeds.set(view, seed);
  return () => {
    if (liveSurfaceSeeds.get(view) === seed) liveSurfaceSeeds.delete(view);
  };
}

/** Look up the live surface seed for `view`, if one is attached. @internal */
export function liveSurfaceExportSeedOf(
  view: HeadlessDocumentView
): LiveSurfaceExportSeed | undefined {
  return liveSurfaceSeeds.get(view);
}

/** True if any story part of `pkg` may hold a tracked-change revision element. */
export function packageMayHaveRevisionSites(pkg: OoxmlPackage): boolean {
  const main = pkg.parts.get(pkg.mainDocumentPart);
  if (main && mayHaveRevisionSite(main.root)) return true;
  for (const section of resolveHeaderFooterPartsBySection(pkg)) {
    for (const part of section.headers.values()) {
      if (mayHaveRevisionSite(part.root)) return true;
    }
    for (const part of section.footers.values()) {
      if (mayHaveRevisionSite(part.root)) return true;
    }
  }
  for (const kind of ['footnote', 'endnote'] as const) {
    const notePart = resolveNotesPart(pkg, kind);
    if (notePart && mayHaveRevisionSite(notePart.root)) return true;
  }
  return false;
}

/**
 * Read-through overlay over a live surface's paragraph break cache. Reads consult the local
 * overlay first and then the live surface's warm cache; writes, retention, and clears stay
 * isolated to the overlay so export passes never evict or mutate the editor's break cache.
 */
export function createReadThroughParagraphCache<T>(
  backing: ParagraphLayoutCache<T>,
  local: ParagraphLayoutCache<T>
): ParagraphLayoutCache<T> {
  const through: ParagraphLayoutCache<T> = {
    retainAcrossPasses: local.retainAcrossPasses,
    keyFor: backing.keyFor
      ? (inputs) => backing.keyFor!(inputs)
      : local.keyFor
        ? (inputs) => local.keyFor!(inputs)
        : undefined,
    get(key: ParagraphLayoutKey): T | undefined {
      const own = local.get(key);
      if (own !== undefined) return own;
      return backing.get(key);
    },
    set(key: ParagraphLayoutKey, value: T): void {
      local.set(key, value);
    },
    release: local.release ? (key) => local.release!(key) : undefined,
    retain(keys: ReadonlySet<ParagraphLayoutKey>): void {
      local.retain(keys);
    },
    retentionPassDue: local.retentionPassDue ? () => local.retentionPassDue!() : undefined,
    clear(): void {
      local.clear();
    },
    get stats() {
      return local.stats;
    },
  };
  // The boxes of the body and the probes of table rows read without touching either cache.
  const [own, live] = [readOnlyBreakCache(local), readOnlyBreakCache(backing)];
  registerParagraphCachePeek(through, (key) => own?.get(key) ?? live?.get(key));
  return through;
}
