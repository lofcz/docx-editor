// Whether two versions of a document differ in characters alone.
//
// Typing changes the text of a run that stands in both versions. Most answers about a document do
// not depend on that text: its sections, its controls and their locks, its tracked changes and
// comments, the tables and their columns. A reader of those keeps its answer over such a commit.

import { childSplices } from '../package/child-edits.ts';
import { WML_NAMESPACE_URI } from '../package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';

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

/** What a run that only shows characters is made of. */
const PLAIN_RUN: ReadonlySet<string> = new Set(['rPr', 't']);
const isWml = (node: OoxmlNode, names: ReadonlySet<string>): node is OoxmlElement =>
  node.kind !== 'textValue' &&
  node.namespaceUri === WML_NAMESPACE_URI &&
  names.has(node.localName);
const RUN: ReadonlySet<string> = new Set(['r']);
/** Marks of a tracked change in the format of a run (`CT_RPr`, ECMA-376 Part 1, 17.13.5). */
const REVISION_MARKS: ReadonlySet<string> = new Set([
  'ins',
  'del',
  'moveFrom',
  'moveTo',
  'rPrChange',
]);

const isPlainRun = (node: OoxmlNode): boolean =>
  isWml(node, RUN) &&
  node.children.every(
    (child) =>
      isWml(child, PLAIN_RUN) &&
      (child.localName === 't' || !child.children.some((own) => isWml(own, REVISION_MARKS)))
  );

/**
 * Whether two versions of a part differ in characters, and in runs that came for characters or went
 * with them: the first letter of an empty paragraph makes a run. Such a run can name a font, and a
 * paragraph that was empty now shows something. Nothing else about a document follows from it.
 */
export function changesOnlyText(before: OoxmlElement, after: OoxmlElement): boolean {
  if (before.id !== after.id || before.kind !== after.kind || before.localName !== after.localName)
    return false;
  if (after.localName === 't' && after.namespaceUri === WML_NAMESPACE_URI) return true;
  if (!sameAttributes(before, after)) return false;
  for (const { from, to, nextFrom, nextTo } of childSplices(before.children, after.children)) {
    if (to - from === nextTo - nextFrom) {
      for (let at = from; at < to; at += 1) {
        const [old, now] = [before.children[at]!, after.children[nextFrom + at - from]!];
        if (old === now) continue;
        if (old.kind === 'textValue' || now.kind === 'textValue') return false;
        if (!changesOnlyText(old, now)) return false;
      }
      continue;
    }
    if (after.kind !== 'paragraph' || (from !== to && nextFrom !== nextTo)) return false;
    const moved = [...before.children.slice(from, to), ...after.children.slice(nextFrom, nextTo)];
    if (!moved.every(isPlainRun)) return false;
  }
  return true;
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
