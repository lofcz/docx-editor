// Whole documents through the layout entry: sections, columns, headers and notes, against the
// old driver, fresh and after edits.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { snapshotLayoutSession } from '../../layout-session-snapshot.ts';
import { flowRoutes } from '../legacy-routes.ts';
import { document, shown, type Wanted } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

type Random = ReturnType<typeof randomFrom>;

const KINDS: readonly (readonly [string, Wanted, number])[] = [
  ['sections', { sections: true }, 60],
  ['headers', { headers: true }, 40],
  ['sections with headers', { sections: true, headers: true }, 60],
  ['notes', { notes: true }, 40],
  ['columns', { sections: true, columns: true }, 40],
  ['everything', { sections: true, columns: true, headers: true, notes: true }, 60],
];

/**
 * Documents with a continuous section that restarts its numbers and puts nothing on the sheet that
 * it shares. Its first page shows the number that the section starts at (`w:pgNumType/@w:start`,
 * ECMA-376 Part 1, 17.6.12). The old driver shows the next one there.
 */
const RESTARTS: Readonly<Record<string, readonly number[]>> = {
  sections: [23, 24],
  'sections with headers': [32],
};

/**
 * Pages that hold only endnotes count for the section they follow, on each of its pages. The old
 * driver counts them on some of its pages.
 */
const withoutSectionSizes = (pages: ReturnType<typeof shown>) =>
  pages.map(({ hasBodyPageFields: _fields, pageFieldSource, ...page }) => ({
    ...page,
    number: (pageFieldSource as { readonly pageNumber?: number } | undefined)?.pageNumber,
  }));

// Notes together with columns are compared in `sections-and-notes.test.ts` and in the filler.
for (const [name, wanted, seeds] of KINDS.filter(([kind]) => kind !== 'everything'))
  test(`${name}: fresh pages equal those of the old driver`, () => {
    flowRoutes.clear();
    for (let seed = 1; seed <= seeds; seed += 1) {
      const { part, options } = document(seed, wanted);
      const [old, pages] = [{ ...options, comparedDriver: true as const }, options]
        .map((own) => shown(layoutSemanticDocument(part, 1, own)))
        .map((own) => (wanted.notes ? withoutSectionSizes(own) : own));
      if (!RESTARTS[name]?.includes(seed)) {
        expect({ seed, pages }).toEqual({ seed, pages: old });
        continue;
      }
      const numbers = [old!, pages!].map((own) =>
        own.map((page) => (page as { pageFieldSource?: { pageNumber: number } }).pageFieldSource?.pageNumber)
      );
      const first = numbers[0]!.findIndex((number, at) => number !== numbers[1]![at]);
      expect(numbers[1]![first]).toBe(numbers[0]![first]! - 1);
    }
    expect([...flowRoutes]).toEqual([['flow', seeds]]);
  });

function edit(part: OoxmlPart, random: Random): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
  const at = random(paragraphs.length);
  const { id } = paragraphs[at]!;
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    { op: 'insertText', paragraphId: id, offset: 0, text: random(3) ? 'x' : 'many words '.repeat(9) },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

for (const [name, wanted] of KINDS)
  test(`${name}: pages after edits equal fresh pages`, () => {
    let [kept, edits] = [0, 0];
    for (let seed = 1; seed <= 12; seed += 1) {
      const { part: first, options } = document(seed, wanted);
      const random = randomFrom(seed + 500);
      const session = createLayoutSession();
      let part = first;
      let before = layoutSemanticDocument(part, 1, { ...options, session });
      for (let step = 0; step < 8; step += 1) {
        const next = edit(part, random);
        if (next === part) continue;
        part = next;
        edits += 1;
        const after = layoutSemanticDocument(part, 1, { ...options, session });
        expect({ seed, step, pages: shown(after) }).toEqual({
          seed,
          step,
          pages: shown(layoutSemanticDocument(part, 1, options)),
        });
        kept += after.pages.filter((page) => before.pages.includes(page)).length;
        before = after;
      }
    }
    expect(kept).toBeGreaterThan(edits / 2);
  });

// A host drops a paused pass for a newer edit and puts the session back as it was before it.
for (const [name, wanted] of KINDS)
  test(`${name}: pages after a pass that was taken back equal fresh pages`, () => {
    let taken = 0;
    for (let seed = 1; seed <= 40; seed += 1) {
      const { part: first, options } = document(seed, wanted);
      const random = randomFrom(seed + 900);
      const session = createLayoutSession();
      layoutSemanticDocument(first, 1, { ...options, session });
      const takeBack = snapshotLayoutSession(session);
      const dropped = edit(edit(first, random), random);
      layoutSemanticDocument(dropped, 1, { ...options, session });
      takeBack();
      taken += Number(dropped !== first);
      for (const part of [edit(dropped, random), edit(first, random)])
        expect({
          seed,
          pages: shown(layoutSemanticDocument(part, 1, { ...options, session })),
        }).toEqual({ seed, pages: shown(layoutSemanticDocument(part, 1, options)) });
    }
    expect(taken).toBeGreaterThan(20);
  });
