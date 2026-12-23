// Pictures and tables in headers and footers that body text runs around.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { layoutContext } from '../../__tests__/anchored-drawing-test-fixtures.ts';
import { furnitureDrawingExclusionsForPage } from '../../furniture-drawing-exclusion.ts';
import { createLayoutSession, layoutSemanticDocument, type LayoutSession } from '../../index.ts';
import { shown } from './document-stories.ts';
import { pageOutline } from './page-outline.ts';
import { standingDocument } from './standing-stories.ts';
import { storedPages } from './stored-pages.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'standing-zones');

/**
 * Documents whose pages are not those of the engine before.
 * - 'keeps': it parted a paragraph from the next one that it keeps with.
 * - 'fills': it left room on a page that the text can use.
 * - 'restart' and 'counted': see `document-flow.test.ts`. 32 and 142 differ by both.
 */
const DIFFERS: Readonly<Record<number, string>> = {
  4: 'keeps',
  32: 'restart',
  81: 'fills',
  142: 'restart',
  145: 'keeps',
  ...Object.fromEntries(
    [22, 58, 62, 75, 85, 101, 103, 108, 110, 130, 141, 149].map((seed) => [seed, 'counted'])
  ),
};

type Options = ReturnType<typeof standingDocument>['options'];
const lay = (part: OoxmlPart, options: Options, session?: LayoutSession) =>
  layoutSemanticDocument(part, 1, {
    ...options,
    inlineDrawingLayout: layoutContext(part),
    ...(session ? { session } : {}),
  });

test('text runs around the objects of the header and footer of its page', () => {
  let around = 0;
  for (let seed = 1; seed <= 150; seed += 1) {
    const { part, options } = standingDocument(seed);
    const layout = lay(part, options);
    around += layout.pages.filter((page) => furnitureDrawingExclusionsForPage(page).length).length;
    stored.expect(seed, pageOutline(layout), DIFFERS[seed]);
  }
  expect(around).toBeGreaterThan(500);
});

test('pages after edits equal fresh pages, also when sheets change sides', () => {
  for (let seed = 1; seed <= 30; seed += 1) {
    const { part: first, options } = standingDocument(seed);
    const random = randomFrom(seed + 500);
    const session = createLayoutSession();
    let part = first;
    lay(part, options, session);
    for (let step = 0; step < 8; step += 1) {
      const body = part.root.children[0]!;
      if (body.kind === 'textValue') throw new Error('no body');
      const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
      const at = random(paragraphs.length);
      const { id } = paragraphs[at]!;
      const ops: Parameters<typeof applyTreeOp>[1][] = [
        { op: 'insertText', paragraphId: id, offset: 0, text: 'x' },
        { op: 'insertText', paragraphId: id, offset: 0, text: 'many more words '.repeat(40) },
        { op: 'splitParagraph', paragraphId: id, offset: 0 },
        { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
      ];
      const result = applyTreeOp(part, ops[random(ops.length)]!);
      if (!result.ok) continue;
      part = result.part;
      expect({ seed, step, pages: shown(lay(part, options, session)) }).toEqual({
        seed,
        step,
        pages: shown(lay(part, options)),
      });
    }
  }
});
