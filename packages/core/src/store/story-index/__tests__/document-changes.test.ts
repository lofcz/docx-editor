// The change record against both versions of the document: on every fixture, for random edits,
// undo and redo. No commit compares a long list, because the edits say where they were.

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
import type { DocumentChange } from '../document-changes.ts';

const FIXTURES = resolve(import.meta.dir, '../../../../../../e2e/fixtures');

const storiesOf = (pkg: OoxmlPackage): Map<string, OoxmlElement> =>
  new Map(
    [...pkg.parts.values()].flatMap((part) =>
      storyRootsOf(part).map(({ root }) => [root.id, root as OoxmlElement] as const)
    )
  );

/** A part without the characters of its texts, and those characters. */
function shapeOf(root: OoxmlNode): { readonly shape: string; readonly texts: readonly string[] } {
  const shape: string[] = [];
  const texts: string[] = [];
  const visit = (node: OoxmlNode): void => {
    shape.push(node.kind, node.id);
    if (node.kind === 'textValue') return void shape.push(node.value);
    if (node.localName === 't') {
      return void texts.push(
        node.children.map((child) => (child.kind === 'textValue' ? child.value : '')).join('')
      );
    }
    shape.push(node.localName, ...node.attributes.map(({ localName, value }) => localName + value));
    node.children.forEach(visit);
    shape.push('/');
  };
  visit(root);
  return { shape: shape.join('|'), texts };
}

function check(before: OoxmlPackage, after: OoxmlPackage, change: DocumentChange): void {
  const texts: { old: string; now: string }[] = [];
  let sameShape = before.parts.size === after.parts.size;
  for (const [name, { root }] of after.parts) {
    const old = before.parts.get(name)?.root;
    if (old === root) continue;
    if (!old) {
      sameShape = false;
      continue;
    }
    const [a, b] = [shapeOf(old), shapeOf(root)];
    if (a.shape !== b.shape) sameShape = false;
    a.texts.forEach((text, at) => {
      if (text !== b.texts[at]) texts.push({ old: text, now: b.texts[at] ?? '' });
    });
  }
  if (change.characters) {
    expect(sameShape).toBe(true);
    expect(change.characters.filter(({ old, now }) => old !== now)).toEqual(texts);
  } else if (sameShape && texts.length > 0)
    expect(texts.some(({ old, now }) => old === '' || now === '')).toBe(true);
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
  const store = new TreePackageStore(pkg, pkg.parts.get(pkg.mainDocumentPart)!);
  const next = random(seed);
  const body = () =>
    [...storiesOf(store.currentPackage()).values()].find(({ kind }) => kind === 'body')!;
  let before = store.currentPackage();
  const seen = { events: 0, typed: 0 };
  store.subscribe((event) => {
    const after = store.currentPackage();
    seen.events += 1;
    if (event.document!.characters) seen.typed += 1;
    check(before, after, event.document!);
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
      session(loaded.package, at + 1, 14);
      expect(childListComparisons()).toEqual(compared);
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
    test(`every step comes from the writers, seed ${seed}`, () => {
      const compared = childListComparisons();
      const seen = session(pkg, seed, 30);
      expect(seen.events).toBeGreaterThan(40);
      expect(seen.typed).toBeGreaterThan(0);
      expect(childListComparisons()).toEqual(compared);
    });

  test('a paste comes from the writers too', () => {
    const store = new TreePackageStore(pkg, pkg.parts.get(pkg.mainDocumentPart)!);
    const before = store.currentPackage();
    const compared = childListComparisons();
    const typed: boolean[] = [];
    store.subscribe((event) => void typed.push(event.document!.characters !== null));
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
    expect(typed).toEqual([false, false, false]);
    expect(childListComparisons()).toEqual(compared);
  });
});
