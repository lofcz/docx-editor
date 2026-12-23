// The bounds of content controls, moved on from edit to edit, are those of a placement from nothing.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlNode, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import {
  attachContentControlBoundaries,
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
  type ContentControlBoundaryWork,
} from '../semantic-layout.ts';
import { contentControlRecordsInPart } from '../content-control-boundary-layout.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { pagesOf } from '../flow/view/pages-of-layout.ts';
import type { PageGeometry, SemanticLayout } from '../semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);
const geometry: PageGeometry = {
  width: 260,
  height: 220,
  margin: { top: 20, right: 20, bottom: 20, left: 20 },
};

type Random = (limit: number) => number;
const randomFrom = (seed: number): Random => {
  let state = seed;
  return (limit) => (state = (state * 48271) % 2147483647) % limit;
};

const run = (text: string) => `<w:r><w:t>${text}</w:t></w:r>`;
const paragraph = (content: string) => `<w:p>${content}</w:p>`;
const control = (content: string) =>
  `<w:sdt><w:sdtPr><w:alias w:val="part"/></w:sdtPr><w:sdtContent>${content}</w:sdtContent></w:sdt>`;
const words = (random: Random) => 'some words of text '.repeat(1 + random(4)).trim();

function block(random: Random, depth: number): string {
  const kind = random(8);
  if (kind < 3) return paragraph(run(words(random)));
  if (kind === 3) return paragraph(run('an ') + control(run('inline')) + run(' control'));
  if (kind === 4) {
    const cell = () =>
      `<w:tc><w:tcPr><w:tcW w:w="2000" w:type="dxa"/></w:tcPr>${block(random, 9)}</w:tc>`;
    const rows = Array.from(
      { length: 1 + random(4) },
      () => `<w:tr>${cell()}${cell()}</w:tr>`
    ).join('');
    return `<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2000"/><w:gridCol w:w="2000"/></w:tblGrid>${rows}</w:tbl>`;
  }
  if (depth > 3) return paragraph(run(words(random)));
  return control(Array.from({ length: 1 + random(5) }, () => block(random, depth + 1)).join(''));
}

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr/></w:body></w:document>`,
    {
      name: '/word/document.xml',
      contentType: 'app/xml',
    }
  );
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

function paragraphsOf(part: OoxmlPart): string[] {
  const found: string[] = [];
  const visit = (node: OoxmlNode): void => {
    if (node.kind === 'textValue') return;
    if (node.kind === 'paragraph') found.push(node.id);
    else node.children.forEach(visit);
  };
  visit(part.root);
  return found;
}

const published = (layout: SemanticLayout) => ({
  all: layout.contentControls,
  pages: layout.pages.map((page) => page.contentControls ?? []),
});

/** The pages as a first layout gives them: other objects, without any control. */
const bare = (layout: SemanticLayout): SemanticLayout => {
  const { contentControls: _all, controlContextToken: _token, ...rest } = layout;
  return {
    ...rest,
    pages: layout.pages.map(({ contentControls: _own, ...page }) => page),
  } as SemanticLayout;
};
const fromNothing = (layout: SemanticLayout, part: OoxmlPart) =>
  published(attachContentControlBoundaries(bare(layout), structuredClone(part)));

function edited(part: OoxmlPart, random: Random): OoxmlPart {
  const ids = paragraphsOf(part);
  const at = random(ids.length);
  const [id, next] = [ids[at]!, ids[at + 1]];
  const controls = contentControlRecordsInPart(part).map((record) => record.id);
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    {
      op: 'insertText',
      paragraphId: id,
      offset: 0,
      text: random(2) ? 'x' : 'more words '.repeat(8),
    },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: next ?? id },
    // A control around text that stands already, and one that leaves its text where it is.
    { op: 'insertContentControl', paragraphId: id, start: 0, end: 4, type: 'plainText' },
    { op: 'removeContentControl', controlId: controls[random(controls.length)] ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

test('bounds after edits, undo and slices are those of a placement from nothing', () => {
  let edits = 0;
  for (let seed = 1; seed <= 12; seed += 1) {
    const random = randomFrom(seed);
    const session = createLayoutSession();
    const cache = createParagraphLayoutCache();
    const lay = (part: OoxmlPart) =>
      layoutSemanticDocument(part, 1, { measurer, geometry, session, cache });
    let part = load(Array.from({ length: 24 }, () => block(random, 0)).join(''));
    const history = [part];
    lay(part);
    for (let step = 0; step < 14; step += 1) {
      const undone = random(5) === 0 && history.length > 1;
      if (undone) part = history.splice(-1 - random(2))[0]!;
      const next = undone ? part : edited(part, random);
      if (!undone && next === part) continue;
      if (!undone) history.push(part);
      part = next;
      edits += 1;
      const layout = lay(part);
      expect({ seed, step, ...published(layout) }).toEqual({
        seed,
        step,
        ...fromNothing(layout, part),
      });
      if (random(4) > 0) continue;
      const pages = layout.pages.slice(0, 1 + random(layout.pages.length));
      const slice = { ...bare(layout), pages: bare(layout).pages.slice(0, pages.length) };
      const first = attachContentControlBoundaries(slice, part);
      expect({ seed, step, ...published(first) }).toEqual({
        seed,
        step,
        ...fromNothing({ ...layout, pages }, part),
      });
    }
  }
  expect(edits).toBeGreaterThan(80);
});

test('an edit in one of many controls makes the bounds of that control again', () => {
  const many = Array.from({ length: 400 }, (_, at) =>
    control(control(paragraph(run(`control ${at}`))) + paragraph(run('below')))
  ).join('');
  const part = load(many);
  const session = createLayoutSession();
  const lay = (of: OoxmlPart) => layoutSemanticDocument(of, 1, { measurer, geometry, session });
  const before = lay(part);
  expect(before.pages.length).toBeGreaterThan(40);
  const paragraphId = paragraphsOf(part)[401]!;
  const result = applyTreeOp(part, {
    op: 'insertText',
    paragraphId,
    offset: 3,
    text: 'x',
  });
  if (!result.ok) throw new Error(result.reason);
  const after = layoutSemanticDocument(result.part, 2, { measurer, geometry });
  // Pages that hold other text than before are new; the others are those of the first layout.
  const same = (at: number) =>
    JSON.stringify(bare(before).pages[at]) === JSON.stringify(bare(after).pages[at]);
  const pages = after.pages.map((page, at) => (same(at) ? before.pages[at]! : page));
  const work: ContentControlBoundaryWork = {
    geometryEntries: 0,
    blockLookups: 0,
    blockCandidates: 0,
    paragraphLookups: 0,
    spanCandidates: 0,
    pageFragments: 0,
  };
  attachContentControlBoundaries(before, part);
  const changed = pages.filter((page, at) => page !== before.pages[at]).length;
  const placed = attachContentControlBoundaries({ ...after, pages }, result.part, undefined, work);
  expect(published(placed)).toEqual(fromNothing(after, result.part));
  expect(changed).toBe(1);
  // One page has room for twelve lines, each in two controls at most.
  expect(work.blockLookups).toBeLessThan(40);
  expect(work.geometryEntries).toBeLessThan(40);
});

test('the page tree of the readers changes where the published pages do', () => {
  const part = load(
    Array.from({ length: 200 }, (_, at) => control(paragraph(run(`control ${at}`)))).join('')
  );
  const session = createLayoutSession();
  const lay = (of: OoxmlPart) => layoutSemanticDocument(of, 1, { measurer, geometry, session });
  const first = lay(part);
  expect(first.pages.length).toBeGreaterThan(10);
  // Every page has a control. The pages of a pass have none until it publishes them.
  expect(first.pages.every((page) => page.contentControls?.length)).toBe(true);
  const before = pagesOf(first);
  const paragraphId = paragraphsOf(part)[100]!;
  const result = applyTreeOp(part, { op: 'insertText', paragraphId, offset: 3, text: 'x' });
  if (!result.ok) throw new Error(result.reason);
  const after = pagesOf(lay(result.part));
  const at = before.indexesNaming(paragraphId)[0]!;
  expect(after.sharesWith(before)).toBe(true);
  expect(after.changesFrom(before)).toEqual([
    { from: at, to: at + 1, nextFrom: at, nextTo: at + 1 },
  ]);
});

test('a control around a paragraph that stands already gets all pages of it', () => {
  const part = load(
    paragraph(run('above')) +
      paragraph(run('a long text that goes on over some pages '.repeat(40))) +
      control(paragraph(run('below'))) +
      paragraph(run('more words '.repeat(60)))
  );
  const layout = layoutSemanticDocument(part, 1, { measurer, geometry });
  const long = paragraphsOf(part)[1]!;
  const own = pagesOf(layout).indexesNaming(long);
  expect(own.length).toBeGreaterThan(2);
  // The same paragraph object, now in a control: nothing moves on the pages.
  const shell = load(control(paragraph(run('x'))));
  const put = (node: OoxmlNode, from: string, to: OoxmlNode): OoxmlNode => {
    if (node.id === from) return to;
    if (node.kind === 'textValue') return node;
    return { ...node, children: node.children.map((child) => put(child, from, to)) } as OoxmlNode;
  };
  const node = (of: OoxmlPart, id: string): OoxmlNode => {
    let found: OoxmlNode | undefined;
    const visit = (at: OoxmlNode): void => {
      if (at.id === id) found = at;
      else if (at.kind !== 'textValue') at.children.forEach(visit);
    };
    visit(of.root);
    return found!;
  };
  const around = node(shell, contentControlRecordsInPart(shell)[0]!.id);
  const held = put(
    { ...around, id: 'around' } as OoxmlNode,
    paragraphsOf(shell)[0]!,
    node(part, long)
  );
  const wrapped = { ...part, root: put(part.root, long, held) } as OoxmlPart;
  for (const fresh of [[], [own[1]!], [own[own.length - 1]!]]) {
    const before = bare(layout);
    attachContentControlBoundaries(before, part);
    const pages = before.pages.map((page, at) => (fresh.includes(at) ? { ...page } : page));
    const now = { ...before, pages };
    const placed = attachContentControlBoundaries(now, wrapped);
    expect(placed.contentControls![0]!.fragments).toHaveLength(own.length);
    expect(published(placed)).toEqual(fromNothing(layout, wrapped));
    // And out of it again.
    expect(published(attachContentControlBoundaries(now, part))).toEqual(fromNothing(layout, part));
  }
});

test('a pass that goes on from an earlier version finds its controls in their places', () => {
  const part = load(
    Array.from({ length: 60 }, (_, at) => control(paragraph(run(`control ${at}`)))).join('')
  );
  const [body] = part.root.children;
  if (!body || body.kind === 'textValue') throw new Error('no body');
  const others = load(control(paragraph(run('one'))) + control(paragraph(run('two'))));
  const own = (others.root.children[0] as typeof body).children.slice(0, 2);
  const withBlocks = (children: readonly OoxmlNode[]): OoxmlPart =>
    ({
      ...part,
      root: { ...part.root, children: [{ ...body, children }] },
    }) as OoxmlPart;
  const come = own.map((node, at) => ({ ...node, id: `come ${at}` }) as OoxmlNode);
  const layout = bare(layoutSemanticDocument(part, 1, { measurer, geometry }));
  const expected = fromNothing(layout, part);
  // Another first block: the last placement of the earlier version stays at hand.
  for (const children of [[...come, ...body.children.slice(1)], body.children.slice(3)]) {
    attachContentControlBoundaries(layout, part);
    const later = withBlocks(children);
    attachContentControlBoundaries(
      bare(layoutSemanticDocument(later, 2, { measurer, geometry })),
      later
    );
    const last = layout.pages.length - 1;
    const pages = layout.pages.map((page, at) => (at === last ? { ...page } : page));
    expect(published(attachContentControlBoundaries({ ...layout, pages }, part))).toEqual(expected);
  }
});

test('a letter that moves no line leaves the list of controls as it is', () => {
  const part = load(
    Array.from({ length: 30 }, (_, at) =>
      control(control(paragraph(run(`control ${at}`))) + paragraph(run('below')))
    ).join('')
  );
  const session = createLayoutSession();
  const lay = (of: OoxmlPart, revision: number) =>
    layoutSemanticDocument(of, revision, { measurer, geometry, session });
  const before = lay(part, 1);
  const paragraphId = paragraphsOf(part)[21]!;
  const typed = applyTreeOp(part, { op: 'insertText', paragraphId, offset: 3, text: 'x' });
  if (!typed.ok) throw new Error(typed.reason);
  const after = lay(typed.part, 2);
  expect(after.contentControls).toBe(before.contentControls!);
  expect(published(after)).toEqual(fromNothing(after, typed.part));
  // The next edit goes on from it.
  const split = applyTreeOp(typed.part, { op: 'splitParagraph', paragraphId, offset: 2 });
  if (!split.ok) throw new Error(split.reason);
  const last = lay(split.part, 3);
  expect(last.contentControls).not.toBe(before.contentControls!);
  expect(published(last)).toEqual(fromNothing(last, split.part));
});
