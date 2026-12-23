// What a table keeps from its earlier pages changes no page, and an edit lays out its own row.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement, type OoxmlNode } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../../store/store/tree-op-apply.ts';
import type { TreeDocOp } from '../../../../store/store/tree-ops.ts';
import { rowBoxesTestRecorder } from '../../../boxes/table-row-boxes.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
} from '../../../index.ts';
import { randomFrom } from '../../__tests__/toy-story.ts';
import { difference, plain, story, type Mix } from './table-stories.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = { width: 260, height: 220, margin: { top: 10, right: 10, bottom: 10, left: 10 } };
const measurer = createFixedMeasurer(6, 14);

function opened(body: string) {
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
    layoutSemanticDocument(part, 1, { measurer, geometry, compatibilityMode: 15 });
  const live = () =>
    layoutSemanticDocument(part, revision, {
      ...{ measurer, geometry, session, cache },
      compatibilityMode: 15,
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
    const recorder = rowBoxesTestRecorder();
    document.live();
    recorder.dispose();
    return recorder.rows;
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
