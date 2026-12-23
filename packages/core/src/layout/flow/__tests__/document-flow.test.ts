// Whole documents through the layout entry: sections, columns, headers and notes, fresh and after
// edits. Pages that hold only endnotes count for the section before them (SECTIONPAGES).

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import {
  createLayoutSession,
  layoutSemanticDocument,
  layoutSemanticDocumentSteps,
} from '../../semantic-layout.ts';
import { snapshotLayoutSession } from '../../layout-session-snapshot.ts';
import { document, shown, type Wanted } from './document-stories.ts';
import { pageOutline } from './page-outline.ts';
import { storedPages } from './stored-pages.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'document-flow');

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
 * ECMA-376 Part 1, 17.6.12). The engine before showed the next one there.
 */
const RESTARTS: Readonly<Record<string, readonly number[]>> = {
  sections: [23, 24],
  'sections with headers': [32],
};

/**
 * Documents with a continuous section that finds no room on the sheet it could share. That sheet
 * does not count for it (`SECTIONPAGES`), and has none of its column lines. The engine before
 * counted it. The documents of `RESTARTS` differ by this too.
 */
const COUNTED: Readonly<Record<string, readonly number[]>> = {
  sections: [54],
  'sections with headers': [27, 58],
  columns: [3, 9, 19, 27],
};

// Notes together with columns are stored in `columns-and-notes.test.ts`.
for (const [name, wanted, seeds] of KINDS.filter(([kind]) => kind !== 'everything'))
  test(`${name}: fresh pages stand where they stood`, () => {
    for (let seed = 1; seed <= seeds; seed += 1) {
      const { part, options } = document(seed, wanted);
      stored.expect(
        `${name} ${seed}`,
        pageOutline(layoutSemanticDocument(part, 1, options)),
        RESTARTS[name]?.includes(seed)
          ? 'restart'
          : COUNTED[name]?.includes(seed)
            ? 'counted'
            : undefined
      );
    }
  });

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
      text: random(3) ? 'x' : 'many words '.repeat(9),
    },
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

const rounded = (_key: string, value: unknown): unknown =>
  typeof value === 'number' ? Math.round(value * 100) / 100 : value;

// A host shows the pages that stand while the pass goes on, or drops the pass for a newer edit.
for (const [name, wanted] of KINDS)
  test(`${name}: pages that stand during a pass are those of its end`, () => {
    let reports = 0;
    for (let seed = 1; seed <= 15; seed += 1) {
      const { part: first, options } = document(seed, wanted, 5);
      const random = randomFrom(seed + 1300);
      const session = createLayoutSession();
      let part = first;
      for (let step = 0; step < 4; step += 1) {
        const steps = layoutSemanticDocumentSteps(part, 1, { ...options, session });
        const end = pageOutline(layoutSemanticDocument(part, 1, options)) as readonly unknown[];
        const dropsAt = random(6);
        let taken = 0;
        for (let next = steps.next(); ; next = steps.next()) {
          if (next.done) {
            expect({ seed, step, pages: shown(next.value) }).toEqual({
              seed,
              step,
              pages: shown(layoutSemanticDocument(part, 1, options)),
            });
            break;
          }
          if (!next.value?.finalize) continue;
          reports += 1;
          const { pages } = next.value.finalize(next.value.pages);
          const places = (own: readonly unknown[]): unknown =>
            JSON.parse(
              JSON.stringify(
                own.map((page) => (page as { readonly blocks: unknown }).blocks),
                rounded
              )
            );
          expect(places(pageOutline({ revision: 1, pages }) as readonly unknown[])).toEqual(
            places(end.slice(0, pages.length))
          );
          if ((taken += 1) > dropsAt) break;
        }
        part = edit(part, random);
      }
    }
    expect(reports).toBeGreaterThan(10);
  });
