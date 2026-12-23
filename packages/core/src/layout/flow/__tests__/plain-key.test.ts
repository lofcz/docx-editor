// A letter that leaves the lines of its paragraph as high as they were fills no page: the pages
// take the new lines where the old ones stood.

import { expect, setDefaultTimeout, test } from 'bun:test';
import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createLayoutSession, layoutSemanticDocument, type SemanticLayout } from '../../index.ts';
import { layoutFrame } from '../../layout-frame.ts';
import { document, shown, type Wanted } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

const KINDS: readonly (readonly [string, Wanted])[] = [
  ['text', {}],
  ['sections', { sections: true }],
  ['headers', { headers: true }],
  ['notes', { notes: true }],
  ['columns', { columns: true }],
];

const lengthOf = (node: OoxmlElement): number =>
  node.children.reduce(
    (sum, child) => sum + (child.kind === 'textValue' ? child.value.length : lengthOf(child)),
    0
  );

function typed(part: OoxmlPart, random: ReturnType<typeof randomFrom>): OoxmlPart {
  const body = part.root.children[0] as OoxmlElement;
  const texts = body.children.filter(
    (child): child is OoxmlElement => child.kind === 'paragraph' && lengthOf(child) > 3
  );
  if (texts.length === 0) return part;
  const paragraph = texts[random(texts.length)]!;
  const offset = random(lengthOf(paragraph));
  const op =
    random(4) === 0
      ? { op: 'deleteText' as const, paragraphId: paragraph.id, start: offset, end: offset + 1 }
      : { op: 'insertText' as const, paragraphId: paragraph.id, offset, text: 'i' };
  const result = applyTreeOp(part, op);
  return result.ok ? result.part : part;
}

/** Where the blocks and their lines stand. */
const places = ({ pages }: SemanticLayout) =>
  pages.map(({ box, fragments }) => [
    box,
    fragments.map((block) => [
      block.id,
      block.box,
      block.kind === 'paragraph' ? block.lines.map((line) => line.box) : [],
    ]),
  ]);

for (const [name, wanted] of KINDS)
  test(`${name}: letters one after the other stand as on fresh pages`, () => {
    let [keys, still, framed] = [0, 0, 0];
    for (let seed = 1; seed <= 8; seed += 1) {
      const { part: first, options } = document(seed, wanted);
      const random = randomFrom(seed + 700);
      const session = createLayoutSession();
      let part = first;
      let before = layoutSemanticDocument(part, 1, { ...options, session });
      for (let revision = 2; revision <= 13; revision += 1) {
        const next = typed(part, random);
        if (next === part) continue;
        part = next;
        const layout = layoutSemanticDocument(part, revision, { ...options, session });
        keys += 1;
        if (session.story!.flow.filled === 0) still += 1;
        if (layoutFrame(layout) === layoutFrame(before)) {
          framed += 1;
          expect(places(layout)).toEqual(places(before));
        }
        before = layout;
        expect({ seed, revision, pages: shown(layout) }).toEqual({
          seed,
          revision,
          pages: shown(layoutSemanticDocument(part, revision, options)),
        });
      }
    }
    if (process.env['LOG_KEYS']) console.log(name, still, 'fill no page', framed, 'framed', keys);
    expect(still).toBeGreaterThan(0);
    expect(framed).toBeGreaterThan(keys / 2);
  });
