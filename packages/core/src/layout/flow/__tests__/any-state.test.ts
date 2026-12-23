// A session goes on from any state: after an edit, an undo, or a pass that was dropped halfway, the
// pages are those of a fresh layout. So a host saves no session before a pass, and restores none.

import { expect, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { layoutSemanticDocumentSteps } from '../../semantic-layout.ts';
import { document, shown, type Wanted } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

type Random = ReturnType<typeof randomFrom>;

function edit(part: OoxmlPart, random: Random): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
  const at = random(paragraphs.length);
  const { id } = paragraphs[at]!;
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    {
      op: 'insertText',
      paragraphId: id,
      offset: 0,
      text: random(2) ? 'x' : 'many words '.repeat(9),
    },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

const KINDS: readonly (readonly [string, Wanted])[] = [
  ['one section with notes', { notes: true }],
  ['one section with headers', { headers: true }],
  [
    'sections, columns, headers and notes',
    { sections: true, columns: true, headers: true, notes: true },
  ],
];

for (const [name, wanted] of KINDS)
  test(`${name}: any order of edits, undo and dropped passes gives fresh pages`, () => {
    const did = { edit: 0, undo: 0, dropped: 0 };
    let [filled, all] = [0, 0];
    for (let seed = 1; seed <= 12; seed += 1) {
      const { part, options } = document(seed, wanted);
      const random = randomFrom(seed + 900);
      const session = createLayoutSession();
      const history = [part];
      let [at, revision] = [0, 1];
      layoutSemanticDocument(part, revision, { ...options, session });
      for (let step = 0; step < 14; step += 1) {
        const way = random(3);
        if (way === 0 && history.length > 1) {
          at = random(history.length);
          did.undo += 1;
        } else {
          const next = edit(history[at]!, random);
          if (next === history[at]) continue;
          history.splice(at + 1, history.length, next);
          at += 1;
          did.edit += 1;
        }
        revision += 1;
        const own = { ...options, session };
        if (random(3) === 0) {
          // The host drops this pass, because the next edit is already there.
          const steps = layoutSemanticDocumentSteps(history[at]!, revision, own);
          let left = 1 + random(4);
          while (left > 0 && !steps.next().done) left -= 1;
          if (left === 0) {
            did.dropped += 1;
            continue;
          }
        }
        const { pages, ...layout } = layoutSemanticDocument(history[at]!, revision, own);
        filled += session.story!.flow.filled;
        all += pages.length;
        expect({ seed, step, pages: shown({ ...layout, pages }) }).toEqual({
          seed,
          step,
          pages: shown(layoutSemanticDocument(history[at]!, revision, options)),
        });
      }
    }
    expect(Math.min(did.edit, did.undo, did.dropped)).toBeGreaterThan(10);
    // An undo fills the pages of the edit that it takes back, not the document.
    expect(filled).toBeLessThan(all * 0.75);
  }, 120_000);
