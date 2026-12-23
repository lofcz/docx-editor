// An undo of a large edit, and its redo, find the pages that the document had.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../semantic-layout.ts';
import { document, shown, type Wanted } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

type Random = ReturnType<typeof randomFrom>;

const KINDS: readonly (readonly [string, Wanted])[] = [
  ['text', {}],
  ['sections', { sections: true }],
  ['headers', { headers: true }],
  ['notes', { notes: true }],
  ['columns', { sections: true, columns: true }],
  ['everything', { sections: true, columns: true, headers: true, notes: true }],
];

const paragraphsOf = (part: OoxmlPart) => {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  return body.children.filter((child) => child.kind === 'paragraph');
};

/** The document with `count` paragraphs more at one place, or with one more letter. */
function edited(part: OoxmlPart, random: Random, count: number): OoxmlPart {
  const paragraphs = paragraphsOf(part);
  const { id } = paragraphs[random(paragraphs.length)]!;
  let next = part;
  const apply = (op: Parameters<typeof applyTreeOp>[1]): void => {
    const result = applyTreeOp(next, op);
    if (result.ok) next = result.part;
  };
  if (count === 0) apply({ op: 'insertText', paragraphId: id, offset: 0, text: 'x' });
  for (let at = 0; at < count; at += 1) {
    apply({ op: 'insertText', paragraphId: id, offset: 0, text: 'many words '.repeat(9) });
    apply({ op: 'splitParagraph', paragraphId: id, offset: 0 });
  }
  return next;
}

for (const [name, wanted] of KINDS)
  test(`${name}: the way back and forth fills no page`, () => {
    for (let seed = 1; seed <= 12; seed += 1) {
      const { part, options } = document(seed, wanted, 3);
      const session = createLayoutSession();
      const lay = (of: OoxmlPart) => layoutSemanticDocument(of, 1, { ...options, session });
      const first = lay(part);
      const large = edited(part, randomFrom(seed + 300), 30);
      const pasted = lay(large);
      expect(session.story!.flow.filled).toBeGreaterThan(0);
      for (const [of, before] of [
        [part, first],
        [large, pasted],
        [part, first],
      ] as const) {
        const now = lay(of);
        expect({ seed, filled: session.story!.flow.filled }).toEqual({ seed, filled: 0 });
        expect(shown(now)).toEqual(shown(before));
      }
    }
  });

test('the way back gives the same page records', () => {
  const { part, options } = document(2, {}, 4);
  const session = createLayoutSession();
  const lay = (of: OoxmlPart) => layoutSemanticDocument(of, 1, { ...options, session });
  const first = lay(part);
  const large = edited(part, randomFrom(7), 30);
  const pasted = lay(large);
  // A letter is typed after the paste and taken back before it.
  lay(edited(large, randomFrom(8), 0));
  expect(lay(large).pages.length).toBe(pasted.pages.length);
  const undone = lay(part);
  expect(undone.pages.every((page, at) => page === first.pages[at])).toBe(true);
  const redone = lay(large);
  expect(redone.pages.length).toBeGreaterThan(first.pages.length);
  expect(session.story!.flow.filled).toBe(0);
});

test('a long text in one paragraph has its way back too', () => {
  const { part, options } = document(2, {}, 4);
  const session = createLayoutSession();
  const lay = (of: OoxmlPart) => layoutSemanticDocument(of, 1, { ...options, session });
  const first = lay(part);
  const { id } = paragraphsOf(part)[0]!;
  const text = 'many words '.repeat(400);
  const long = applyTreeOp(part, { op: 'insertText', paragraphId: id, offset: 0, text });
  if (!long.ok) throw new Error('not applied');
  lay(long.part);
  expect(session.story!.flow.filled).toBeGreaterThan(1);
  const undone = lay(part);
  expect(session.story!.flow.filled).toBe(0);
  expect(undone.pages.every((page, at) => page === first.pages[at])).toBe(true);
});

// Any version can follow any other one, also after several edits from an earlier one.
for (const [name, wanted] of KINDS)
  test(`${name}: pages on a walk through the versions equal fresh pages`, () => {
    for (let seed = 1; seed <= 8; seed += 1) {
      const { part, options } = document(seed, wanted);
      const random = randomFrom(seed + 700);
      const session = createLayoutSession();
      const versions = [part];
      layoutSemanticDocument(part, 1, { ...options, session });
      for (let step = 0; step < 14; step += 1) {
        const from = versions[random(versions.length)]!;
        const next = random(2) ? from : edited(from, random, [0, 0, 1, 12][random(4)]!);
        versions.push(next);
        expect({
          seed,
          step,
          pages: shown(layoutSemanticDocument(next, 1, { ...options, session })),
        }).toEqual({ seed, step, pages: shown(layoutSemanticDocument(next, 1, options)) });
      }
    }
  });
