import { afterAll, expect, mock, test } from 'bun:test';
import * as ownership from '../table-border-ownership.ts';

// The border ownership budget is far larger than any fixture. Shrink it for this file only.
// Every page of a table has a budget of its own, so a long table keeps the borders of its later
// pages: the layout engine before this one had one budget for the whole pass, and they lost them.
let limit: number | undefined;
// Captured before mocking: the namespace binding is live and would point at the wrapper.
const createBudget = ownership.createTableBorderOwnershipBudget;
const original = { ...ownership };
mock.module('../table-border-ownership.ts', () => ({
  ...original,
  createTableBorderOwnershipBudget: (cap?: number) =>
    limit === undefined ? createBudget(cap) : { intervalsRemaining: limit },
}));
afterAll(() => {
  limit = undefined;
});

const { applyTreeOp } = await import('../../store/store/tree-ops.ts');
const { readOoxmlPart, serializeOoxmlPart } = await import('@docx-editor.dev/core/store');
const { createLayoutSession } = await import('../layout-session.ts');
const { createParagraphLayoutCache } = await import('../layout-cache.ts');
const { readTableStructure } = await import('../semantic-table.ts');
const { finalizedWithHeadroom } = await import('../table-budget-proof.ts');
const { lay, load, styleCascade } = await import('./table-row-keep-fixtures.ts');
import type { OoxmlElement, OoxmlPart } from '@docx-editor.dev/core/store';
import type { SemanticLayout, TableFragmentRecord } from '../semantic-records.ts';

const p = (text: string) =>
  '<w:p><w:pPr><w:widowControl w:val="0"/>' +
  '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/></w:pPr>' +
  `<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
// A cell's own thick top and left rules win interior conflicts only when the resolver can
// find the neighbor that owns them, which is what the ownership budget pays for.
const thick =
  '<w:tcBorders><w:top w:val="single" w:sz="24"/><w:left w:val="single" w:sz="24"/></w:tcBorders>';
const row = (i: number) =>
  `<w:tr>${[0, 1, 2].map((c) => `<w:tc><w:tcPr>${thick}</w:tcPr>${p(i === 0 && c === 1 ? 'the widest cell text' : `r${i}c${c}`)}</w:tc>`).join('')}</w:tr>`;
const borders =
  '<w:tblBorders>' +
  ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((edge) => `<w:${edge} w:val="single" w:sz="4"/>`)
    .join('') +
  '</w:tblBorders>';
const autofit = (rows: number) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${borders}</w:tblPr>` +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>` +
  `${Array.from({ length: rows }, (_, i) => row(i)).join('')}</w:tbl>`;
const tableNode = (part: OoxmlPart): OoxmlElement =>
  part.root.children
    .find((node) => node.kind === 'body')!
    .children.find((node) => node.kind === 'table')! as OoxmlElement;
const tables = (layout: SemanticLayout): TableFragmentRecord[] =>
  layout.pages
    .flatMap((page) => page.fragments)
    .filter((fragment): fragment is TableFragmentRecord => fragment.kind === 'table');
const reparsed = (part: OoxmlPart): OoxmlPart => {
  const result = readOoxmlPart(serializeOoxmlPart(part), {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw Error(result.reason);
  return result.part;
};
const insert = (part: OoxmlPart, row: number, text: string): OoxmlPart => {
  const id = readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[row]!.cells[1]!
    .blocks[0]!.id;
  const edit = applyTreeOp(part, { op: 'insertText', paragraphId: id, offset: 0, text });
  if (!edit.ok) throw Error(edit.reason);
  return edit.part;
};

test('every page of a table has an ownership budget of its own', () => {
  const part = load(autofit(30));
  limit = undefined;
  const unlimited = lay(part);
  limit = 40;
  const limited = lay(part);
  expect(tables(limited).length).toBeGreaterThan(2);
  expect(tables(limited)).toEqual(tables(unlimited));
  expect(tables(limited).every(finalizedWithHeadroom)).toBe(true);
  // A page that spends it loses border ownership.
  limit = 5;
  const spent = lay(part);
  expect(tables(spent)[0]).not.toEqual(tables(unlimited)[0]!);
  expect(tables(spent).some(finalizedWithHeadroom)).toBe(false);
  limit = undefined;
});

test('edits on pages that spent their budget give the pages of a fresh layout', () => {
  limit = 5;
  const part = load(autofit(30));
  const before = lay(part);
  const last = 29;
  const wider = insert(part, last, 'an even wider cell text ');
  expect(tables(lay(wider))[0]!.columnEdges).not.toEqual(tables(before)[0]!.columnEdges);
  // Other text in columns that keep their widths.
  const late = insert(part, last, 'x');
  const early = insert(part, 1, 'x');
  expect(tables(lay(late))[0]!.columnEdges).toEqual(tables(before)[0]!.columnEdges);
  for (const next of [wider, late, early]) {
    const session = createLayoutSession();
    const cache = createParagraphLayoutCache();
    lay(part, 15, { session, cache });
    expect(lay(next, 15, { session, cache }).pages).toEqual(lay(reparsed(next)).pages);
  }
  limit = undefined;
});
