// What a table keeps from its earlier pages changes no page, and an edit lays out its own row.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement, type OoxmlNode } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../../store/store/tree-op-apply.ts';
import type { TreeDocOp } from '../../../../store/store/tree-ops.ts';
import { watchedRows } from '../../../boxes/__tests__/watched-rows.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
  type SemanticLayoutOptions,
} from '../../../index.ts';
import { randomFrom } from '../../__tests__/toy-story.ts';
import { difference, plain, story, type Mix } from './table-stories.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = { width: 260, height: 220, margin: { top: 10, right: 10, bottom: 10, left: 10 } };
const measurer = createFixedMeasurer(6, 14);

function opened(body: string, options: Partial<SemanticLayoutOptions> = {}) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache<never>({ maxEntries: 8000 });
  let part = read.part;
  let revision = 1;
  const fresh = () =>
    layoutSemanticDocument(part, 1, { measurer, geometry, compatibilityMode: 15, ...options });
  const live = () =>
    layoutSemanticDocument(part, revision, {
      ...{ measurer, geometry, session, cache },
      compatibilityMode: 15,
      ...options,
    });
  return {
    fresh,
    live,
    root: () => part.root,
    edit(op: TreeDocOp) {
      const done = applyTreeOp(part, op);
      if (!done.ok) throw new Error(JSON.stringify(done));
      part = done.part;
      revision += 1;
    },
  };
}

function paragraphsOf(node: OoxmlNode, inTable = false): { id: string; inTable: boolean }[] {
  if (node.kind === 'textValue') return [];
  if (node.kind === 'paragraph') return [{ id: node.id, inTable }];
  const within = inTable || node.kind === 'table';
  return (node as OoxmlElement).children.flatMap((child) => paragraphsOf(child, within));
}

const MIXES: Readonly<Record<string, Mix>> = {
  plain: {},
  keeps: { keeps: true, heights: true, breaks: true, nested: true },
  merges: { merges: true, keeps: true, heights: true, breaks: true },
  spacing: { spacing: true, merges: true, keeps: true },
};

for (const [name, mix] of Object.entries(MIXES))
  test(`edited tables lay out as the same document laid out anew: ${name}`, () => {
    const wrong: string[] = [];
    for (let seed = 1; seed <= 10; seed += 1) {
      const random = randomFrom(seed);
      const document = opened(story(seed, mix));
      document.live();
      for (let step = 0; step < 10; step += 1) {
        const all = paragraphsOf(document.root());
        const { id: paragraphId } = all[random(all.length)]!;
        document.edit(
          random(3) === 0
            ? { op: 'splitParagraph', paragraphId, offset: 0 }
            : { op: 'insertText', paragraphId, offset: 0, text: 'more '.repeat(1 + random(4)) }
        );
        const found = difference(plain(document.fresh().pages), plain(document.live().pages));
        if (found) wrong.push(`story ${seed}, step ${step}, ${found}`);
        if (found) break;
      }
    }
    expect(wrong).toEqual([]);
  }, 120_000);

// The editor gives each paragraph a value for what it shows of the rest of the document, as the
// target of a link. All of a table were one value once: another paragraph in one cell, or another
// target of one link, laid out every row and filled every page of the table again.
test('another value of one cell, and another paragraph in one, leave the other rows as they are', () => {
  const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const rows = Array.from(
    { length: 80 },
    (_, at) => `<w:tr>${cell(`row ${at}`)}${cell('b')}</w:tr>`
  );
  const values = new Map<string, string>();
  const valueOf = (id: string): string => values.get(id) ?? 'as before';
  const document = opened(
    `<w:p/><w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows.join('')}</w:tbl><w:p/>`,
    {
      projectionTokenForParagraph: (node) => (node.kind === 'paragraph' ? valueOf(node.id) : ''),
      get projectionEpoch() {
        return JSON.stringify([...values]);
      },
    }
  );
  let before = document.live().pages;
  expect(before.length).toBeGreaterThan(4);
  const cells = paragraphsOf(document.root()).filter(({ inTable }) => inTable);
  const { id } = cells[100]!;
  const at = before.findIndex((page) => JSON.stringify(page.fragments).includes(`"${id}"`));
  expect(at).toBeGreaterThan(1);
  const edits: Record<string, () => void> = {
    'another paragraph': () => document.edit({ op: 'splitParagraph', paragraphId: id, offset: 0 }),
    'another value': () => {
      values.set(id, 'another');
      document.edit({ op: 'insertText', paragraphId: cells[101]!.id, offset: 0, text: 'x' });
    },
  };
  for (const [name, edit] of Object.entries(edits)) {
    edit();
    const rows = watchedRows();
    const { pages } = document.live();
    const laidOut = rows.mock.calls.length;
    rows.mockRestore();
    expect(plain(pages)).toEqual(plain(document.fresh().pages));
    expect([name, laidOut]).toEqual([name, 1]);
    for (let index = 0; index < at; index += 1)
      expect([name, index, pages[index] === before[index]]).toEqual([name, index, true]);
    before = pages;
  }
});

/** The whole rows laid out by a key in a cell, and by Enter above the table. */
function rowsLaidOut(rows: number): { readonly key: number; readonly enter: number } {
  const cell = (text: string) => `<w:tc><w:p><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;
  const table =
    '<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>' +
    Array.from(
      { length: rows },
      (_, at) => `<w:tr>${cell(`row ${at}`)}${cell('text')}</w:tr>`
    ).join('') +
    '</w:tbl>';
  const document = opened(`<w:p><w:r><w:t>above</w:t></w:r></w:p>${table}<w:p/>`);
  document.live();
  const paragraphs = paragraphsOf(document.root());
  const counted = (op: TreeDocOp): number => {
    document.edit(op);
    const watched = watchedRows();
    document.live();
    const laidOut = watched.mock.calls.length;
    watched.mockRestore();
    return laidOut;
  };
  const inCell = paragraphs.filter(({ inTable }) => inTable)[10]!.id;
  const text = 'a longer text that takes one more line in its cell ';
  return {
    key: counted({ op: 'insertText', paragraphId: inCell, offset: 0, text }),
    enter: counted({ op: 'splitParagraph', paragraphId: paragraphs[0]!.id, offset: 0 }),
  };
}

test('an edit lays out the same few rows in a table of 20 and of 2,000', () => {
  const short = rowsLaidOut(20);
  expect(rowsLaidOut(2000)).toEqual(short);
  expect(short.key).toBeLessThanOrEqual(2);
  expect(short.enter).toBeLessThanOrEqual(2);
}, 120_000);
