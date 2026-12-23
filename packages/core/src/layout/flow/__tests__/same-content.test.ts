// A block that only moved shares its content token with the record before it, so paint compares
// nothing. Here every such pair is compared in full.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { sameBlockElsewhere } from '../../../output/semantic-paint-record-equality.ts';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
  type SemanticLayoutOptions,
} from '../../index.ts';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { story } from '../fill/__tests__/table-stories.ts';
import type { BlockFragmentRecord } from '../../semantic-records.ts';
import { sameContent } from '../view/same-content.ts';
import { document } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(60_000);

interface Story {
  readonly part: OoxmlPart;
  readonly options: Pick<SemanticLayoutOptions, 'measurer' | 'geometry'>;
}

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
function tables(seed: number): Story {
  const body = story(seed, { merges: true, nested: true, heights: true, keeps: true });
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const margin = { top: 10, right: 10, bottom: 10, left: 10 };
  const geometry = { width: 260, height: 400, margin };
  return { part: read.part, options: { measurer: createFixedMeasurer(6, 14), geometry } };
}

const KINDS: readonly ((seed: number) => Story)[] = [
  (seed) => document(seed, { sections: true }),
  (seed) => document(seed, { headers: true, notes: true }),
  (seed) => document(seed, { sections: true, columns: true, headers: true, notes: true }),
  tables,
];

test('records with one content differ in their height on the page and in nothing else', () => {
  let [moved, movedTables, stayed] = [0, 0, 0];
  for (const make of KINDS)
    for (let seed = 1; seed <= 12; seed += 1) {
      const first = make(seed);
      const { options } = first;
      const session = createLayoutSession();
      const random = randomFrom(seed + 900);
      let { part } = first;
      const earlier = new Map<string, BlockFragmentRecord[]>();
      for (let revision = 1; revision <= 8; revision += 1) {
        const { pages } = layoutSemanticDocument(part, revision, { ...options, session });
        for (const fragment of pages.flatMap(({ fragments }) => fragments)) {
          const before = earlier.get(fragment.id) ?? [];
          for (const old of before) {
            if (old === fragment) stayed += 1;
            else if (sameContent(old, fragment)) {
              const same =
                sameBlockElsewhere(old, fragment, 100_000) ||
                JSON.stringify(old) === JSON.stringify(fragment);
              if (!same)
                expect({ seed, revision, fragment }).toEqual({ seed, revision, fragment: old });
              moved += 1;
              if (fragment.kind === 'table') movedTables += 1;
            }
          }
          earlier.set(fragment.id, [...before.filter((old) => old !== fragment), fragment]);
        }
        const body = part.root.children[0]!;
        if (body.kind === 'textValue') throw new Error('no body');
        const paragraphs = body.children.filter(({ kind }) => kind === 'paragraph');
        const at = random(paragraphs.length);
        const { id } = paragraphs[at]!;
        const result = applyTreeOp(
          part,
          random(3) === 0
            ? { op: 'insertText', paragraphId: id, offset: 0, text: 'more words '.repeat(9) }
            : random(2) === 0 && paragraphs[at + 1]
              ? { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]!.id }
              : { op: 'splitParagraph', paragraphId: id, offset: 0 }
        );
        if (result.ok) ({ part } = result);
      }
    }
  expect(moved).toBeGreaterThan(200);
  expect(movedTables).toBeGreaterThan(5);
  expect(stayed).toBeGreaterThan(200);
});
