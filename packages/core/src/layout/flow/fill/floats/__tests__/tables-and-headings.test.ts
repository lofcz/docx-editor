// Tables beside the pictures of their page, with pictures in their cells, and headings that keep
// with a paragraph whose picture finds no room.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { layoutSemanticDocument } from '../../../../index.ts';
import type { SemanticLayoutOptions } from '../../../../semantic-layout-options.ts';
import { storedPages } from '../../../__tests__/stored-pages.ts';
import { outlineWithFloats, shown } from './float-outline.ts';
import { paragraph, picture, words } from './float-stories.ts';
import { document, randomBody, type Wanted } from './frame-stories.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'tables-and-headings');
/** The engine before showed the picture over text of a paragraph that it had moved to a new page. */
const DIFFERENT: readonly string[] = ['beside 33/12', 'cells 45/12', 'beside 45/12'];

function check(name: string, body: string, mode: number): void {
  const { part, options } = document(body, mode);
  const layout = layoutSemanticDocument(part, 1, options);
  const compared: SemanticLayoutOptions = { ...options, comparedDriver: true };
  const old = layoutSemanticDocument(part, 1, compared);
  const isDifferent = DIFFERENT.includes(name);
  expect({ name, same: Bun.deepEquals(shown(layout.pages), shown(old.pages)) }).toEqual({
    name,
    same: !isDifferent,
  });
  const reason = isDifferent ? 'the picture stood over text' : undefined;
  stored.expect(name, outlineWithFloats(layout), reason);
}

const KINDS: Readonly<Record<string, Wanted>> = {
  beside: { from: 'text', noFrames: true, tables: true, pictures: 'text' },
  cells: { from: 'text', noFrames: true, tables: true, pictures: 'cells' },
};

for (const [kind, wanted] of Object.entries(KINDS))
  test(`tables, ${kind}`, () => {
    for (let seed = 1; seed <= 60; seed += 1)
      for (const mode of [15, 12]) check(`${kind} ${seed}/${mode}`, randomBody(seed, wanted), mode);
  });

test('a heading goes on with the picture of the next paragraph', () => {
  const heading = (count: number): string => paragraph(words(count), '<w:keepNext/>');
  for (const mode of [15, 12])
    for (const wrap of ['square', 'topAndBottom'] as const)
      for (const from of ['paragraph', 'line'] as const)
        for (const count of [1, 6])
          for (let above = 7; above < 14; above += 1)
            check(
              `heading ${mode} ${wrap} ${from} ${count} ${above}`,
              paragraph(words(1)).repeat(above) +
                heading(count) +
                paragraph(
                  picture(1, { wrap, from, x: 0, y: 12, width: 80, height: 65 }) + words(10)
                ) +
                paragraph(words(3)),
              mode
            );
});
