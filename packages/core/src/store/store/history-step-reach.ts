// How far an undo or a redo reaches, for the change that it publishes.
//
// A step back installs an earlier package. Most steps take back typing or the format of some
// words, and then every block stands where it stood: only runs of the paragraphs differ. Readers
// of the change do as little for such a step as for the edit itself. The two packages share all
// that the step does not touch, so finding this out costs the size of the change.

import { childSplices } from '../package/child-edits.ts';
import type { OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';
import {
  CONTROL,
  DRAWING,
  FIELD,
  FORMAT_CHANGE,
  MOVE_NODE,
  MOVE_START,
  NESTED_PARAGRAPH,
  NOTE,
  paragraphContentFlags,
} from '../package/paragraph-content-flags.ts';

/** Content that readers follow by its own changes, which a step does not name. */
const NAMED_ELSEWHERE =
  FIELD | DRAWING | NESTED_PARAGRAPH | NOTE | CONTROL | MOVE_NODE | MOVE_START | FORMAT_CHANGE;

/**
 * The paragraphs whose runs differ between two packages of one history, or null when anything
 * else differs: another part, a block, a property of a paragraph or of a table.
 */
export function paragraphsOfHistoryStep(
  before: OoxmlPackage,
  after: OoxmlPackage,
  partName: string
): ReadonlySet<string> | null {
  if (!sameAround(before, after, partName)) return null;
  const [old, now] = [before.parts.get(partName), after.parts.get(partName)];
  const paragraphs = new Set<string>();
  if (!old || !now || !collect(old.root, now.root, paragraphs)) return null;
  return paragraphs.size > 0 ? paragraphs : null;
}

/** Whether the packages are the same but for one part. */
function sameAround(before: OoxmlPackage, after: OoxmlPackage, partName: string): boolean {
  for (const name in after) {
    const key = name as keyof OoxmlPackage;
    if (key !== 'parts' && before[key] !== after[key]) return false;
  }
  if (before.parts.size !== after.parts.size) return false;
  for (const [name, part] of after.parts)
    if (name !== partName && before.parts.get(name) !== part) return false;
  return true;
}

function collect(before: OoxmlElement, after: OoxmlElement, paragraphs: Set<string>): boolean {
  if (before.id !== after.id || before.kind !== after.kind) return false;
  if (before.attributes !== after.attributes) return false;
  if (after.kind === 'paragraph') {
    paragraphs.add(after.id);
    return onlyRunsDiffer(before, after);
  }
  if (before.children.length !== after.children.length) return false;
  for (const { from, to, nextFrom, nextTo } of childSplices(before.children, after.children)) {
    if (to - from !== nextTo - nextFrom) return false;
    for (let at = from; at < to; at += 1) {
      const [old, now] = [before.children[at]!, after.children[nextFrom + at - from]!];
      if (old === now) continue;
      if (old.kind === 'textValue' || now.kind === 'textValue') return false;
      if (!collect(old, now, paragraphs)) return false;
    }
  }
  return true;
}

const isRun = ({ kind }: OoxmlNode): boolean =>
  kind === 'run' || kind === 'revisionInsert' || kind === 'revisionDelete';

/** Whether everything but the runs, tracked ones among them, stands as it stood. */
function onlyRunsDiffer(before: OoxmlElement, after: OoxmlElement): boolean {
  if ((paragraphContentFlags(before) | paragraphContentFlags(after)) & NAMED_ELSEWHERE)
    return false;
  const old = before.children.filter((child) => !isRun(child));
  const now = after.children.filter((child) => !isRun(child));
  return old.length === now.length && old.every((child, at) => child === now[at]);
}
