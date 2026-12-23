// An undo or a redo of typing or of a format names the paragraphs that it changed, as the edit
// did. Every other step says nothing of its reach, and readers look at the whole story.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '../package/ooxml-tree.ts';
import type { TreeDocOp } from '../store/tree-op-types.ts';
import { TreeDocumentStore } from '../store/tree-store.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (content: string): string => `<w:p>${content}</w:p>`;

function storeOf(body: string): TreeDocumentStore {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return new TreeDocumentStore(read.part);
}

/** The ids of the paragraphs of the body, those in cells included. */
function paragraphIds(store: TreeDocumentStore): string[] {
  const ids: string[] = [];
  const visit = (node: { id: string; kind: string; children?: readonly unknown[] }): void => {
    if (node.kind === 'paragraph') ids.push(node.id);
    for (const child of node.children ?? []) visit(child as Parameters<typeof visit>[0]);
  };
  visit(store.part.root);
  return ids;
}

const reachOf = (change: ReturnType<TreeDocumentStore['undo']>) =>
  change && { impact: change.impact, dirty: change.dirty };

function stepsOf(store: TreeDocumentStore, ops: readonly TreeDocOp[]) {
  const result = store.transact((transaction) => {
    for (const op of ops) transaction.apply(op);
  });
  if (!result.ok) throw new Error(result.reason);
  return { undo: reachOf(store.undo()), redo: reachOf(store.redo()) };
}

const UNKNOWN = { impact: 'flow-structural', dirty: [] };
const BODY = paragraph(run('first')) + paragraph(run('second')) + paragraph(run('third'));

test('typing, deleting and a format reach the paragraphs they changed', () => {
  const store = storeOf(BODY);
  const [first, second] = paragraphIds(store) as [string, string];
  const insert = (paragraphId: string): TreeDocOp => ({
    op: 'insertText',
    paragraphId,
    offset: 2,
    text: 'xy',
  });
  const one = { impact: 'text-local', dirty: [first] };
  expect(stepsOf(store, [insert(first)])).toEqual({ undo: one, redo: one });
  const both = { impact: 'text-local', dirty: [first, second] };
  expect(stepsOf(store, [insert(first), insert(second)])).toEqual({ undo: both, redo: both });
  expect(stepsOf(store, [{ op: 'deleteText', paragraphId: first, start: 0, end: 3 }])).toEqual({
    undo: one,
    redo: one,
  });
});

test('text in a cell reaches the paragraph of the cell', () => {
  const cell = `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="900"/></w:tblGrid><w:tr><w:tc><w:tcPr/>${paragraph(run('cell'))}</w:tc></w:tr></w:tbl>`;
  const store = storeOf(paragraph(run('above')) + cell + paragraph(run('below')));
  const inCell = paragraphIds(store)[1]!;
  const reach = { impact: 'text-local', dirty: [inCell] };
  expect(stepsOf(store, [{ op: 'insertText', paragraphId: inCell, offset: 1, text: 'x' }])).toEqual(
    { undo: reach, redo: reach }
  );
});

test('a split, and text together with a split, say nothing of their reach', () => {
  const store = storeOf(BODY);
  const [first, second] = paragraphIds(store) as [string, string];
  const split: TreeDocOp = { op: 'splitParagraph', paragraphId: second, offset: 3 };
  expect(stepsOf(store, [split])).toEqual({ undo: UNKNOWN, redo: UNKNOWN });
  store.undo();
  expect(
    stepsOf(store, [{ op: 'insertText', paragraphId: first, offset: 0, text: 'x' }, split])
  ).toEqual({ undo: UNKNOWN, redo: UNKNOWN });
});

test('text beside a field says nothing of its reach', () => {
  const field = '<w:fldSimple w:instr=" PAGE "><w:r><w:t>1</w:t></w:r></w:fldSimple>';
  const store = storeOf(paragraph(run('page ') + field) + paragraph(run('next')));
  const [first] = paragraphIds(store) as [string];
  expect(stepsOf(store, [{ op: 'insertText', paragraphId: first, offset: 1, text: 'x' }])).toEqual({
    undo: UNKNOWN,
    redo: UNKNOWN,
  });
});

test('an undo of a header reaches every page that shows it', () => {
  const store = storeOf(BODY);
  store.setStoryRef({ kind: 'headerFooter', partName: '/word/document.xml' } as never);
  const [first] = paragraphIds(store) as [string];
  const reach = { impact: 'global', dirty: [] };
  expect(stepsOf(store, [{ op: 'insertText', paragraphId: first, offset: 1, text: 'x' }])).toEqual({
    undo: reach,
    redo: reach,
  });
});
