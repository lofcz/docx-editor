// The text a paint compares to learn whether a set of paragraphs is the one it drew with. A
// document with a long table of contents has hundreds of them, and the set stays the same
// object while no table of contents changes.

const keys = new WeakMap<ReadonlySet<string>, string>();

/** The ids of `paragraphs`, sorted, as one text. The set must not change afterwards. */
export function paragraphSetKey(paragraphs: ReadonlySet<string> | undefined): string {
  if (!paragraphs) return '';
  let key = keys.get(paragraphs);
  if (key === undefined) {
    key = [...paragraphs].sort().join(',');
    keys.set(paragraphs, key);
  }
  return key;
}
