// Whether two versions of a document differ in characters alone.
//
// Typing changes the text of a run that stands in both versions. Most answers about a document do
// not depend on that text: its sections, its controls and their locks, its tracked changes and
// comments, the tables and their columns. A reader of those keeps its answer over such a commit.

import { childSplices } from '../package/child-edits.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement } from '../package/ooxml-tree.ts';

/** The text of one `w:t` in both versions. Neither is empty. */
export interface CharacterChange {
  readonly old: string;
  readonly now: string;
}

/**
 * The texts that differ between two versions of a part, or null when anything else differs too.
 * A text that begins or ends as empty counts as another structure: its run then shows, or no
 * longer shows, a glyph.
 */
export function characterChanges(
  before: OoxmlElement,
  after: OoxmlElement
): readonly CharacterChange[] | null {
  const changes: CharacterChange[] = [];
  return collect(before, after, changes) ? changes : null;
}

function collect(before: OoxmlElement, after: OoxmlElement, changes: CharacterChange[]): boolean {
  if (before.id !== after.id || before.kind !== after.kind || before.localName !== after.localName)
    return false;
  // `xml:space` follows the characters, so the attributes of a text are not compared.
  if (after.localName === 't' && after.namespaceUri === WML_NAMESPACE_URI) {
    const change = { old: textOf(before), now: textOf(after) };
    changes.push(change);
    return change.old !== '' && change.now !== '';
  }
  if (!sameAttributes(before, after)) return false;
  if (before.children.length !== after.children.length) return false;
  for (const { from, to, nextFrom, nextTo } of childSplices(before.children, after.children)) {
    if (to - from !== nextTo - nextFrom) return false;
    for (let at = from; at < to; at += 1) {
      const old = before.children[at]!;
      const now = after.children[nextFrom + at - from]!;
      if (old === now) continue;
      if (old.kind === 'textValue' || now.kind === 'textValue') return false;
      if (!collect(old, now, changes)) return false;
    }
  }
  return true;
}

function textOf(text: OoxmlElement): string {
  let value = '';
  for (const child of text.children) if (child.kind === 'textValue') value += child.value;
  return value;
}

function sameAttributes({ attributes: old }: OoxmlElement, { attributes: now }: OoxmlElement) {
  if (old === now) return true;
  if (old.length !== now.length) return false;
  for (let at = 0; at < old.length; at += 1) {
    const [a, b] = [old[at]!, now[at]!];
    if (a.localName !== b.localName || a.namespaceUri !== b.namespaceUri || a.value !== b.value)
      return false;
  }
  return true;
}
