// The change record against both versions of the document: on every fixture, for random edits,
// undo and redo, applying the record to the old story must give the new one.

import { describe, expect, test } from 'bun:test';
import { readdirSync, readFileSync } from 'node:fs';
import { resolve } from 'node:path';
import {
  readOoxmlPackage,
  readOoxmlPart,
  storyParagraphs,
  storyRootsOf,
  TreePackageStore,
  writeOoxmlPackage,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPackage,
  type OoxmlParagraphNode,
  type TreeDocOp,
} from '../../index.ts';
import { childListComparisons } from '../../package/child-edits.ts';
import { withPart } from '../../package/ooxml-package.ts';
import { paragraphLength } from '../../store/tree-op-segments.ts';
import type { DocumentChange, StoryChange } from '../story-change.ts';
import { PLAIN_ROLE, type ParagraphRoles, type StoryFacts } from '../story-facts.ts';
import { containerIn, StoryIndexer, type StoryIndex } from '../story-index.ts';

const FIXTURES = resolve(import.meta.dir, '../../../../../../e2e/fixtures');

const child = (node: OoxmlNode | undefined, name: string): OoxmlElement | undefined =>
  node && node.kind !== 'textValue'
    ? (node.children.find((c) => c.kind !== 'textValue' && c.localName === name) as
        OoxmlElement | undefined)
    : undefined;
const ROLES: ParagraphRoles = {
  of: (paragraph) => ({
    ...PLAIN_ROLE,
    keepsNext: child(child(paragraph, 'pPr'), 'keepNext') !== undefined,
  }),
  changedSince: () => null,
  continuedCells: () => new Set(),
};

const containerOf = (node: OoxmlNode): OoxmlElement | null =>
  node.kind === 'textValue' ? null : containerIn(node);
const storiesOf = (pkg: OoxmlPackage): Map<string, OoxmlElement> =>
  new Map(
    [...pkg.parts.values()].flatMap((part) =>
      storyRootsOf(part).map(({ root }) => [root.id, root as OoxmlElement] as const)
    )
  );

/** A reader that holds only its own old lists, the record, and lookups by id in the new tree. */
function moved(old: OoxmlElement, now: OoxmlElement, change: StoryChange): readonly OoxmlNode[] {
  const splices = change.splices.filter(({ container }) => container === now.id);
  const children: OoxmlNode[] = [];
  let at = 0;
  for (const { from, to, nextFrom, nextTo } of splices) {
    children.push(...old.children.slice(at, from));
    expect(children.length).toBe(nextFrom);
    for (const node of now.children.slice(nextFrom, nextTo)) {
      const before = old.children.slice(from, to).find(({ id }) => id === node.id);
      const [a, b] = [before && containerOf(before), containerOf(node)];
      // Lists inside a kept block follow the record as well.
      if (a && b && a.id === b.id) expect(moved(a, b, change)).toEqual(b.children);
      children.push(node);
    }
    at = to;
  }
  children.push(...old.children.slice(at));
  return children;
}

const paragraphsOf = (root: OoxmlElement | undefined): Map<string, OoxmlNode> =>
  new Map(root ? storyParagraphs(root).map((node) => [node.id, node] as const) : []);
const propertiesOf = (node: OoxmlNode) => child(node, 'pPr');
const plain = (index: StoryIndex): unknown[] =>
  index.blocks
    .toArray()
    .map(({ node, facts, content }) => [node, facts, content && plain(content)]);

function check(before: OoxmlPackage, after: OoxmlPackage, change: DocumentChange): void {
  const [old, now] = [storiesOf(before), storiesOf(after)];
  const named = new Map(change.stories.map((story) => [story.story, story]));
  for (const id of new Set([...old.keys(), ...now.keys()])) {
    const [from, to] = [old.get(id), now.get(id)];
    const record = named.get(id);
    if (from === to) {
      expect(record).toBeUndefined();
      continue;
    }
    if (from && to) expect(moved(from, to, record!)).toEqual(to.children);
    const [a, b] = [paragraphsOf(from), paragraphsOf(to)];
    for (const paragraph of new Set([...a.keys(), ...b.keys()])) {
      const [x, y] = [a.get(paragraph), b.get(paragraph)];
      const kind = record!.paragraphs.get(paragraph);
      if (x === y) expect([undefined, 'structure']).toContain(kind);
      else if (!x || !y) expect(kind).toBe('structure');
      else if (propertiesOf(x) !== propertiesOf(y))
        expect(['properties', 'structure']).toContain(kind!);
      else expect(kind).toBeDefined();
    }
    if (!from || !to) continue;
    const fresh = [from, to].map((root) => new StoryIndexer(ROLES).of(root).blocks.summary);
    for (const fact of Object.keys(fresh[0]!) as (keyof StoryFacts)[])
      if (typeof fresh[0]![fact] === 'number' && fresh[0]![fact] !== fresh[1]![fact])
        expect([...record!.facts]).toContain(fact);
  }
}

function random(seed: number): (below: number) => number {
  let state = seed;
  return (below) => {
    state = (Math.imul(state, 1103515245) + 12345) & 0x7fffffff;
    return Math.floor((state / 0x80000000) * below);
  };
}

/** A session of random edits in the body, checked at every event. */
function session(pkg: OoxmlPackage, seed: number, steps: number) {
  const store = new TreePackageStore(pkg, pkg.parts.get(pkg.mainDocumentPart)!, {
    paragraphRoles: () => ROLES,
  });
  const next = random(seed);
  const body = () =>
    [...storiesOf(store.currentPackage()).values()].find(({ kind }) => kind === 'body')!;
  store.storyIndex(body());
  let before = store.currentPackage();
  const seen = { events: 0, derived: 0 };
  store.subscribe((event) => {
    const after = store.currentPackage();
    seen.events += 1;
    if (event.document!.stories.some(({ derived }) => derived)) seen.derived += 1;
    check(before, after, event.document!);
    const index = store.storyIndex(body());
    expect(plain(index)).toEqual(plain(new StoryIndexer(ROLES).of(body())));
    before = after;
  });
  const group = {} as never;
  for (let step = 0; step < steps; step += 1) {
    const paragraphs = storyParagraphs(body()) as readonly OoxmlParagraphNode[];
    const at = next(paragraphs.length);
    const paragraph = paragraphs[at]!;
    const length = paragraphLength(paragraph);
    const paragraphId = paragraph.id;
    const apply = (ops: readonly TreeDocOp[], options = {}) =>
      store.transact({ kind: 'body' }, (ctx) => ops.forEach((op) => ctx.apply(op)), options);
    switch (next(11)) {
      case 0:
        apply([{ op: 'splitParagraph', paragraphId, offset: next(length + 1) }]);
        break;
      case 1:
        if (paragraphs[at + 1])
          apply([{ op: 'joinParagraphs', firstId: paragraphId, secondId: paragraphs[at + 1]!.id }]);
        break;
      case 2:
        apply([{ op: 'deleteBlock', blockId: paragraphId }]);
        break;
      case 3:
        if (length > 0)
          apply([
            {
              op: 'setRunProperties',
              paragraphId,
              start: 0,
              end: 1 + next(length),
              properties: [{ localName: 'b' }],
            },
          ]);
        break;
      case 4:
        apply([
          { op: 'setParagraphProperties', paragraphId, properties: [{ localName: 'keepNext' }] },
        ]);
        break;
      case 5:
        if (length > 0) apply([{ op: 'deleteText', paragraphId, start: 0, end: 1 + next(length) }]);
        break;
      case 6:
        // Many places in one step, as an assistant writes.
        apply(
          paragraphs
            .filter((_, index) => index % 7 === at % 7)
            .map(({ id }) => ({ op: 'insertText', paragraphId: id, offset: 0, text: 'm' }))
        );
        break;
      case 7:
        if (store.beginComposition({ kind: 'body' })) {
          for (const text of ['k', 'ka'])
            apply([{ op: 'insertText', paragraphId, offset: 0, text }]);
          store.endComposition();
        }
        break;
      case 8:
        store.undo();
        break;
      case 9:
        store.undo();
        store.redo();
        break;
      default:
        for (let key = 0; key < 3; key += 1)
          apply([{ op: 'insertText', paragraphId, offset: 0, text: 'x' }], { historyGroup: group });
    }
  }
  while (store.canUndo) store.undo();
  while (store.canRedo) store.redo();
  return seen;
}

describe('random edits on the fixture documents', () => {
  for (const [at, name] of (readdirSync(FIXTURES, { recursive: true }) as string[]).entries()) {
    if (!name.endsWith('.docx')) continue;
    const loaded = readOoxmlPackage(new Uint8Array(readFileSync(resolve(FIXTURES, name))));
    if (!loaded.ok) continue;
    test(name, () => {
      const compared = childListComparisons();
      const { derived } = session(loaded.package, at + 1, 14);
      expect(childListComparisons()).toEqual(compared);
      expect(derived).toBe(0);
    });
  }
});

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
/** A fixture package with another body. */
function withBody(blocks: readonly string[]): OoxmlPackage {
  const loaded = readOoxmlPackage(new Uint8Array(readFileSync(resolve(FIXTURES, 'empty.docx'))));
  if (!loaded.ok) throw new Error(loaded.reason);
  const main = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${blocks.join('')}<w:sectPr/></w:body></w:document>`,
    { name: main.name, contentType: main.contentType }
  );
  if (!read.ok) throw new Error(read.reason);
  return withPart(loaded.package, read.part);
}
const p = (text: string) => `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
const longTable = (rows: number) =>
  `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid>${Array.from(
    { length: rows },
    (_, row) => `<w:tr><w:tc>${p(`r${row}`)}</w:tc></w:tr>`
  ).join('')}</w:tbl>`;

describe('in lists that are too long to compare', () => {
  const pkg = withBody(
    Array.from({ length: 400 }, (_, at) => (at === 200 ? longTable(120) : p(`text ${at}`)))
  );

  for (const seed of [1, 2, 3])
    test(`every record comes from the writers, seed ${seed}`, () => {
      const compared = childListComparisons();
      const seen = session(pkg, seed, 30);
      expect(seen.events).toBeGreaterThan(40);
      expect(seen.derived).toBe(0);
      expect(childListComparisons()).toEqual(compared);
    });

  test('a paste comes from the writers too', () => {
    const store = new TreePackageStore(pkg, pkg.parts.get(pkg.mainDocumentPart)!);
    let before = store.currentPackage();
    const derived: boolean[] = [];
    store.subscribe((event) => {
      check(before, store.currentPackage(), event.document!);
      derived.push(event.document!.stories.some((story) => story.derived));
      before = store.currentPackage();
    });
    const body = [...storiesOf(before).values()].find(({ kind }) => kind === 'body')!;
    const pasted = store.applyFragmentPaste(
      { kind: 'body' },
      {
        paragraphId: body.children[50]!.id,
        offset: 2,
        fragmentBytes: writeOoxmlPackage(withBody([p('one'), longTable(3), p('two'), p('three')])),
        lastMarkCovered: false,
      }
    );
    expect(pasted.ok).toBe(true);
    store.undo();
    store.redo();
    expect(derived).toEqual([false, false, false]);
  });
});
