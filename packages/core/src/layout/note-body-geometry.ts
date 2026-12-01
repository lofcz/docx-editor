import type { PageRecord, SemanticLayout } from './semantic-records.ts';

// Note reserves belong to the body box that admitted them. Header projections can
// change that box while the body part and note stories keep their identities.
const geometryBySession = new WeakMap<
  object,
  { readonly part: object; readonly pages: readonly PageRecord[] }
>();

function samePageBodyBox(a: PageRecord, b: PageRecord): boolean {
  if (a === b) return true;
  return (
    a.box.width === b.box.width &&
    a.box.height === b.box.height &&
    a.contentBox.x - a.box.x === b.contentBox.x - b.box.x &&
    a.contentBox.y - a.box.y === b.contentBox.y - b.box.y &&
    a.contentBox.width === b.contentBox.width &&
    a.contentBox.height === b.contentBox.height
  );
}

export function noteBodyGeometryChanged(
  session: object | undefined,
  layout: SemanticLayout,
  part: object
): boolean {
  if (!session) return false;
  const previous = geometryBySession.get(session);
  const current = layout.pages;
  geometryBySession.set(session, { part, pages: current });
  // Tree edits already invalidate settlement by part identity. Preserve their
  // reserve seed: it carries the established bounded search across edits.
  if (previous?.part !== part) return false;
  // A changed page count alone is a result of note pagination, not a changed
  // constraint. Compare only sheets that already had a reserve context.
  const limit = Math.min(previous.pages.length, current.length);
  for (let i = 0; i < limit; i += 1) {
    if (!samePageBodyBox(previous.pages[i]!, current[i]!)) return true;
  }
  return false;
}
