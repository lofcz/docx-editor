// A change of one paragraph's text, laid out by the box of that paragraph alone.
// It goes with `layout/kept-pages.ts`, when the page flow reads the change itself.
//
// Every key, deletion, composition step, dictated phrase and undo of them commits a change of
// text. This asks for the new box before a layout pass starts. When the box cannot answer, the
// pass runs as it always did.

import type { BlockReservations } from '../layout/block-reservations.ts';
import type { KeptPages } from '../layout/kept-pages.ts';
import type { LayoutScope } from '../layout/layout-scheduler.ts';
import type { LayoutSession } from '../layout/layout-session.ts';
import type { SemanticLayout } from '../layout/semantic-records.ts';
import type { SemanticLayoutOptions } from '../layout/semantic-layout-options.ts';
import type { OoxmlPackage } from '../store/package/ooxml-package.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import { DEPENDENCY_KEY_IDS } from '../store/registry/frozen-ids.ts';

export interface KeptPagesHost {
  readonly pages: KeptPages;
  session(): LayoutSession;
  /** The layout on the page, and the package it shows. */
  shown(): SemanticLayout;
  shownPackage(): OoxmlPackage;
  package(): OoxmlPackage;
  /** A pass of the live session over another version of the main part. Nothing is published. */
  layOut(body: OoxmlPart, revision: number): void;
  /** A pass, an opening or a batch of formats is not finished. */
  busy(): boolean;
  /** Only pages below the view wait for a pass, and that pass reads the whole document anew. */
  resting(): boolean;
  reservations(): BlockReservations | undefined;
  collapse(): SemanticLayoutOptions['contentControlCollapse'];
  measurer(): SemanticLayoutOptions['measurer'];
}

/** The paragraph, when the commits since the last layout changed nothing but its text. */
function onlyParagraphOf(scope: LayoutScope): string | null {
  if (
    scope.impact !== 'text-local' ||
    scope.structural ||
    scope.created.size > 0 ||
    scope.deleted.size > 0 ||
    scope.paragraphIds.size !== 1
  )
    return null;
  for (const key of scope.dependencyKeys) if (key !== DEPENDENCY_KEY_IDS.story) return null;
  return scope.paragraphIds.values().next().value!;
}

/**
 * Whether a change can start from a session that lags behind in `paragraphId`: it is there
 * again, or it lays out everything anyway.
 */
const staysAt = (scope: LayoutScope, paragraphId: string): boolean =>
  scope.impact === 'global' ||
  [...scope.paragraphIds].every((id) => id === paragraphId || scope.created.has(id));

/** The layout with the new text, or null when that needs a pass. */
export function layoutOfTextChange(host: KeptPagesHost, scope: LayoutScope): SemanticLayout | null {
  if (host.busy()) return null;
  const [was, now] = [host.shownPackage(), host.package()];
  const before = was.parts.get(was.mainDocumentPart);
  const after = now.parts.get(now.mainDocumentPart);
  if (!before || !after || before === after) return null;
  const lagging = host.resting() ? null : host.pages.laggingIn(host.session());
  if (lagging !== null && !staysAt(scope, lagging)) host.layOut(before, host.shown().revision);
  const paragraphId = onlyParagraphOf(scope);
  if (paragraphId === null) return null;
  const session = host.session();
  const update = host.pages.update(session, host.shown(), {
    paragraphId,
    before,
    after,
    revision: scope.revision,
    reservations: host.reservations(),
    collapse: host.collapse(),
    measurer: host.measurer(),
  });
  if (!update) return null;
  session.stats = { ...session.stats, placed: 1, reusedPages: update.layout.pages.length };
  return update.layout;
}
