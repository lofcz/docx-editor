import { describe, expect, test } from 'bun:test';
import { changedChildren, recordChildEdit } from '../child-edits.ts';
import { replaceNode } from '../ooxml-edit.ts';
import { readOoxmlPart, type OoxmlElement, type OoxmlNode, type OoxmlPart } from '../ooxml-tree.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** A w:document with one w:p (CT_P, ECMA-376 Part 1, 17.3.1.22) per text. */
function document(count: number): OoxmlPart {
  const body = Array.from({ length: count }, (_, i) => `<w:p><w:r><w:t>p${i}</w:t></w:r></w:p>`);
  const parsed = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${body.join('')}</w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!parsed.ok) throw new Error(parsed.reason);
  return parsed.part;
}

const blocksOf = (part: OoxmlPart) => (part.root.children[0] as OoxmlElement).children;

/** The part with a new object for the paragraph at `index`, as an edit in it leaves it. */
function edited(part: OoxmlPart, index: number): OoxmlPart {
  const paragraph = blocksOf(part)[index] as OoxmlElement;
  const result = replaceNode(part, paragraph.id, { ...paragraph });
  if (!result.ok) throw new Error('The edit was refused');
  return result.part;
}

/** The answer of a plain comparison of the two lists. */
const compared = (previous: readonly OoxmlNode[], next: readonly OoxmlNode[]) =>
  next.flatMap((node, index) => (node === previous[index] ? [] : [index]));

/** `list` with a count of the items read from it. */
function counted(list: readonly OoxmlNode[]) {
  const counts = { reads: 0 };
  const proxy = new Proxy(list, {
    get(target, key, receiver) {
      if (typeof key === 'string' && /^\d+$/.test(key)) counts.reads += 1;
      return Reflect.get(target, key, receiver);
    },
  });
  return { list: proxy, counts };
}

describe('changed children', () => {
  test('a recorded edit reads only the child it changed', () => {
    const before = document(3000);
    const previous = counted(blocksOf(before));
    const next = counted(blocksOf(edited(before, 1500)));
    recordChildEdit(previous.list, next.list, 1500);
    expect(changedChildren(previous.list, next.list, 8)).toEqual([1500]);
    expect(changedChildren(next.list, previous.list, 8)).toEqual([1500]);
    expect(previous.counts.reads + next.counts.reads).toBe(4);
  });

  test('random edits, undone and repeated, give the places of a plain comparison', () => {
    let seed = 11;
    const random = (limit: number) => {
      seed = (seed * 1103515245 + 12345) % 2147483648;
      return seed % limit;
    };
    const history = [document(200)];
    for (let step = 0; step < 150; step += 1) {
      // Continue from an earlier state now and then, as an edit after an undo does.
      const from = history[random(4) === 0 ? random(history.length) : history.length - 1]!;
      history.push(edited(from, random(200)));
      const a = blocksOf(history[random(history.length)]!);
      const b = blocksOf(history[random(history.length)]!);
      expect(changedChildren(a, b, 200)).toEqual(compared(a, b));
    }
  });

  test('more changes than the limit give no answer', () => {
    const before = document(100);
    const after = edited(edited(before, 3), 60);
    expect(changedChildren(blocksOf(before), blocksOf(after), 1)).toBeUndefined();
    expect(changedChildren(blocksOf(before), blocksOf(after), 2)).toEqual([3, 60]);
  });

  test('an added or removed child gives no answer, and a list equals itself', () => {
    const before = document(100);
    const removed = replaceNode(before, blocksOf(before)[5]!.id, blocksOf(before)[5]!);
    expect(removed.ok).toBe(true);
    expect(changedChildren(blocksOf(before), blocksOf(before).slice(1), 100)).toBeUndefined();
    expect(changedChildren(blocksOf(before), blocksOf(before), 0)).toEqual([]);
  });
});
