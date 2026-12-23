import { describe, expect, test } from 'bun:test';
import {
  changedChildren,
  changedWindow,
  comparedWindow,
  ChildCounter,
  ChildFinder,
  ChildText,
  childSplices,
  commitChildSplices,
  comparedChildren,
  childListComparisons,
  recordChildSplices,
  recordPropertiesAndRun,
  reverseSplices,
  type ChildSplices,
} from '../child-edits.ts';
import {
  insertChildren,
  moveChild,
  removeNode,
  replaceChildren,
  replaceNode,
  type OoxmlEditResult,
} from '../ooxml-edit.ts';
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
  const result = replaceNode(part, paragraph.id, { ...paragraph }, { deferValidation: true });
  if (!result.ok) throw new Error('The edit was refused');
  return result.part;
}

/** The answer of a plain comparison of the two lists. */
const different = (previous: readonly OoxmlNode[], next: readonly OoxmlNode[]) =>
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
    recordChildSplices(previous.list, next.list, [
      { from: 1500, to: 1501, nextFrom: 1500, nextTo: 1501 },
    ]);
    expect(changedChildren(previous.list, next.list, 8)).toEqual([1500]);
    expect(changedChildren(next.list, previous.list, 8)).toEqual([1500]);
    expect(previous.counts.reads + next.counts.reads).toBe(2);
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
      expect(changedChildren(a, b, 200)).toEqual(different(a, b));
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

/** `previous` with the changed ranges taken from `next`. */
function applied(
  previous: readonly OoxmlNode[],
  next: readonly OoxmlNode[],
  splices: ChildSplices
) {
  const out: OoxmlNode[] = [];
  let at = 0;
  for (const { from, to, nextFrom, nextTo } of splices) {
    expect(from).toBeGreaterThanOrEqual(at);
    out.push(...previous.slice(at, from));
    expect(out.length).toBe(nextFrom);
    out.push(...next.slice(nextFrom, nextTo));
    at = to;
  }
  return [...out, ...previous.slice(at)];
}
const width = (splices: ChildSplices) =>
  splices.reduce((sum, { from, to, nextFrom, nextTo }) => sum + to - from + nextTo - nextFrom, 0);

describe('splices of a child list', () => {
  let seed = 5;
  const random = (limit: number): number => {
    seed = (seed * 1103515245 + 12345) % 2147483648;
    return Math.floor((seed / 2147483648) * limit);
  };
  let named = 0;
  const paragraph = (from: OoxmlNode): OoxmlNode => {
    const id = `/word/document.xml#test:${(named += 1)}`;
    return from.kind === 'textValue'
      ? { ...from, id }
      : ({ ...from, id, children: from.children.map(paragraph) } as OoxmlNode);
  };
  const taken = (result: OoxmlEditResult): OoxmlPart => {
    if (!result.ok) throw new Error('The edit was refused');
    return result.part;
  };
  let wholeLists = 0;
  /** One edit through a random primitive. */
  function step(part: OoxmlPart): OoxmlPart {
    const blocks = blocksOf(part);
    const body = part.root.children[0]!.id;
    const at = random(blocks.length);
    const defer = { deferValidation: true };
    switch (random(6)) {
      case 0:
        return taken(insertChildren(part, body, at, [paragraph(blocks[0]!)], defer));
      case 1:
        return taken(removeNode(part, blocks[at]!.id, defer));
      case 2:
        return taken(
          moveChild(
            part,
            body,
            blocks[at]!.id,
            blocks[(at + 1 + random(80)) % blocks.length]!.id,
            defer
          )
        );
      case 3: {
        // A writer that hands over a whole list, changed at both ends.
        wholeLists += 1;
        const list = blocks.slice(2);
        list.splice(random(list.length), 1 + random(3), paragraph(blocks[0]!));
        return taken(replaceChildren(part, body, [paragraph(blocks[1]!), ...list], defer));
      }
      default:
        return edited(part, at);
    }
  }

  test('random edits, commits and undone states give the change between any two of them', () => {
    const before = childListComparisons();
    wholeLists = 0;
    const committed = [document(260)];
    for (let commit = 0; commit < 120; commit += 1) {
      const base = committed[random(5) === 0 ? random(committed.length) : committed.length - 1]!;
      let part = base;
      for (let edits = 1 + random(12); edits > 0; edits -= 1) part = step(part);
      const splices = commitChildSplices(blocksOf(base), blocksOf(part));
      expect(applied(blocksOf(base), blocksOf(part), splices)).toEqual([...blocksOf(part)]);
      // Exact: no wider than a comparison of the two lists.
      expect(width(splices)).toBeLessThanOrEqual(
        width(comparedChildren(blocksOf(base), blocksOf(part))) + 6
      );
      expect(childSplices(blocksOf(part), blocksOf(base))).toEqual(reverseSplices(splices));
      committed.push(part);
    }
    // Only the writer that hands over a whole list compares.
    expect(wholeLists).toBeGreaterThan(0);
    expect(childListComparisons() - before).toBe(wholeLists);
    for (let pair = 0; pair < 200; pair += 1) {
      const a = blocksOf(committed[random(committed.length)]!);
      const b = blocksOf(committed[random(committed.length)]!);
      expect(applied(a, b, childSplices(a, b))).toEqual([...b]);
    }
  });

  test('the window of an edit is known without reading the list', () => {
    let part = document(400);
    for (let commit = 0; commit < 100; commit += 1) {
      const blocks = blocksOf(part);
      const at = 1 + random(blocks.length - 2);
      const defer = { deferValidation: true };
      part = taken(
        commit % 3 === 0
          ? removeNode(part, blocks[at]!.id, defer)
          : insertChildren(part, part.root.children[0]!.id, at, [paragraph(blocks[0]!)], defer)
      );
      const before = childListComparisons();
      const { first, oldPast, newPast } = changedWindow(blocks, blocksOf(part));
      expect({ first, oldPast, newPast }).toEqual(comparedWindow(blocks, blocksOf(part)));
      expect(childListComparisons()).toBe(before);
    }
    expect(changedWindow(blocksOf(part), [...blocksOf(part)])).toEqual({
      first: blocksOf(part).length,
      oldPast: blocksOf(part).length,
      newPast: blocksOf(part).length,
    });
  });

  test('a finder and a counter follow the edits and read the changed children only', () => {
    let reads = 0;
    const rare = (node: OoxmlNode): boolean => {
      reads += 1;
      return Bun.hash(node.id) % 17n === 0n;
    };
    const finder = new ChildFinder(rare);
    const counter = new ChildCounter(rare);
    const committed = [document(400)];
    finder.in(blocksOf(committed[0]!));
    counter.count(blocksOf(committed[0]!));
    for (let commit = 0; commit < 100; commit += 1) {
      const base = committed[random(5) === 0 ? random(committed.length) : committed.length - 1]!;
      const blocks = blocksOf(base);
      const at = 1 + random(blocks.length - 2);
      const defer = { deferValidation: true };
      const part = taken(
        commit % 3 === 0
          ? removeNode(base, blocks[at]!.id, defer)
          : insertChildren(base, base.root.children[0]!.id, at, [paragraph(blocks[0]!)], defer)
      );
      commitChildSplices(blocks, blocksOf(part));
      reads = 0;
      const found = finder.in(blocksOf(part));
      const count = counter.count(blocksOf(part));
      expect(reads).toBeLessThanOrEqual(4);
      expect(found).toEqual(blocksOf(part).flatMap((node, index) => (rare(node) ? [index] : [])));
      expect(count).toBe(found.length);
      committed.push(part);
    }
  });

  test('a joined text reads only the changed children while their texts stay', () => {
    let reads = 0;
    const text = new ChildText((node) => {
      reads += 1;
      return Bun.hash(node.id) % 17n === 0n ? node.id : '';
    }, '|');
    let part = document(400);
    const named = () => blocksOf(part).filter(({ id }) => Bun.hash(id) % 17n === 0n);
    const expected = () =>
      named()
        .map(({ id }) => id)
        .join('|');
    expect(text.of(blocksOf(part))).toBe(expected());
    for (let commit = 0; commit < 40; commit += 1) {
      const before = blocksOf(part);
      part = edited(part, 7 + commit * 9);
      commitChildSplices(before, blocksOf(part));
      reads = 0;
      expect(text.of(blocksOf(part))).toBe(expected());
      expect(reads).toBe(2);
    }
    const before = blocksOf(part);
    const removed = removeNode(part, named()[3]!.id, { deferValidation: true });
    if (!removed.ok) throw new Error('The edit was refused');
    part = removed.part;
    commitChildSplices(before, blocksOf(part));
    expect(text.of(blocksOf(part))).toBe(expected());
  });

  test('a split and a join say what they wrote: the properties and one run', () => {
    const nodes = blocksOf(document(200));
    const [first, ...rest] = nodes.slice(0, 100) as [OoxmlNode, ...OoxmlNode[]];
    const added = nodes.slice(100);
    const other = { ...first } as OoxmlNode;
    const versionsOf = (list: readonly OoxmlNode[]): (readonly OoxmlNode[])[] => [
      list.slice(0, 40),
      [...list, ...added],
      [other, ...list.slice(1, 40)],
      [other, ...list.slice(1), ...added],
      [other, ...added],
      [other],
      [...list],
    ];
    for (const next of versionsOf([first, ...rest])) {
      const previous = [first, ...rest];
      recordPropertiesAndRun(previous, next);
      const compared = childListComparisons();
      const splices = childSplices(previous, next);
      expect(childListComparisons()).toBe(compared);
      expect(splices).toEqual(comparedChildren(previous, next));
    }
  });

  test('a list without a record is compared once', () => {
    const list = blocksOf(document(100));
    const other = [...list.slice(0, 20), paragraph(list[0]!), ...list.slice(40), list[30]!];
    const before = childListComparisons();
    const splices = childSplices(list, other);
    expect(splices).toEqual([
      { from: 20, to: 40, nextFrom: 20, nextTo: 21 },
      { from: 100, to: 100, nextFrom: 81, nextTo: 82 },
    ]);
    expect(childSplices(other, list)).toEqual(reverseSplices(splices));
    expect(childListComparisons()).toBe(before + 1);
  });

  test('three thousand edits of one transaction are one step after the commit', () => {
    const base = document(3000);
    let part = base;
    for (let at = 0; at < 3000; at += 1) part = edited(part, (at * 7) % 3000);
    const before = childListComparisons();
    expect(commitChildSplices(blocksOf(base), blocksOf(part))).toEqual([
      { from: 0, to: 3000, nextFrom: 0, nextTo: 3000 },
    ]);
    expect(childListComparisons()).toBe(before);
  });
});
