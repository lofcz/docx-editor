// The records of standing pages are not read again after an edit. They have to equal those of a fresh
// layout, also where only the block below the page changed and its border or its colour goes on there.

import { expect, setDefaultTimeout, test } from 'bun:test';
import {
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../../index.ts';
import { layoutSemanticDocumentSteps } from '../../semantic-layout.ts';
import type { SemanticLayout } from '../../semantic-records.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(60_000);

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const options = {
  measurer: createFixedMeasurer(6, 14),
  geometry: { width: 300, height: 200, margin: { top: 20, right: 30, bottom: 20, left: 30 } },
};

/** Paragraphs side by side with the same border share it (CT_PBdr, ECMA-376 Part 1, 17.3.1.24). */
const KINDS = [
  '',
  '<w:shd w:val="clear" w:fill="FFFF00"/><w:spacing w:before="120" w:after="120"/>',
  '<w:pBdr><w:top w:val="single" w:sz="8" w:space="0"/><w:bottom w:val="single" w:sz="8" w:space="0"/></w:pBdr>',
];

test('edits anywhere leave the pages with the records of a fresh layout', () => {
  let [kept, pagesOfAll] = [0, 0];
  for (let seed = 1; seed <= 25; seed += 1) {
    const random = randomFrom(seed);
    // Every version takes its blocks from here, so versions share them as the store does.
    const pool = Array.from({ length: 160 }, () => {
      const kind = KINDS[random(5)] ?? KINDS[1 + random(2)]!;
      // A page that ends with a break does not read the block below it.
      const end = random(6) === 0 ? '<w:r><w:br w:type="page"/></w:r>' : '';
      return `<w:p><w:pPr>${kind}</w:pPr><w:r><w:t>${'words '.repeat(1 + random(3))}</w:t></w:r>${end}</w:p>`;
    });
    const read = readOoxmlPart(
      `<w:document xmlns:w="${W}"><w:body>${pool.join('')}</w:body></w:document>`,
      { name: '/word/document.xml', contentType: 'application/xml' }
    );
    if (!read.ok) throw new Error(read.reason);
    const body = read.part.root.children[0] as OoxmlElement;
    const spare = [...body.children];
    let blocks = spare.splice(0, 100);
    const version = (): OoxmlPart =>
      ({
        ...read.part,
        root: { ...read.part.root, children: [{ ...body, children: blocks }] },
      }) as OoxmlPart;
    const session = createLayoutSession();
    layoutSemanticDocument(version(), 1, { ...options, session });
    for (let revision = 2; revision <= 16; revision += 1) {
      const at = random(blocks.length - 3);
      const come = spare.splice(random(spare.length - 3), random(3));
      const gone = blocks.slice(at, at + random(3));
      blocks = [...blocks.slice(0, at), ...come, ...blocks.slice(at + gone.length)];
      spare.push(...gone);
      // A newer edit drops the pass somewhere on its way.
      const dropped = random(4) === 0 ? random(12) : 0;
      const steps = layoutSemanticDocumentSteps(version(), revision, { ...options, session });
      for (let step = 0; step < dropped; step += 1) if (steps.next().done) break;
      if (dropped > 0) continue;
      const { pages } = layoutSemanticDocument(version(), revision, { ...options, session });
      const fresh = layoutSemanticDocument(version(), revision, options);
      kept += session.story!.flow.kept;
      pagesOfAll += pages.length;
      expect({
        seed,
        revision,
        pages: JSON.stringify(pages.map((page) => page.fragments)),
      }).toEqual({
        seed,
        revision,
        pages: JSON.stringify(fresh.pages.map((page) => page.fragments)),
      });
    }
  }
  expect(kept).toBeGreaterThan(pagesOfAll * 0.5);
});

/** Versions of one body that share their blocks, as the store makes them. */
function sharedBlocks(xml: string) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${xml}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'application/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const { part } = read;
  const body = part.root.children[0] as OoxmlElement;
  const version = (children: readonly OoxmlNode[]): OoxmlPart =>
    ({ ...part, root: { ...part.root, children: [{ ...body, children }] } }) as OoxmlPart;
  return { blocks: body.children, version };
}

const PAGE_END = '<w:r><w:br w:type="page"/></w:r>';

test('pages behind a new page keep the lists of their blocks', () => {
  const page = `<w:p><w:r><w:t>text</w:t></w:r></w:p><w:p>${PAGE_END}</w:p>`;
  const { blocks, version } = sharedBlocks(page.repeat(12));
  const session = createLayoutSession();
  const before = layoutSemanticDocument(version(blocks.slice(2)), 1, { ...options, session });
  const { pages } = layoutSemanticDocument(version(blocks), 2, { ...options, session });
  expect(pages).toHaveLength(before.pages.length + 1);
  for (let at = 1; at < before.pages.length; at += 1)
    expect(pages[at + 1]!.fragments).toBe(before.pages[at]!.fragments);
});

test('controls that come and go on moved pages stand as in a fresh layout', () => {
  let shown = 0;
  for (let seed = 1; seed <= 12; seed += 1) {
    const random = randomFrom(seed);
    const text = Array.from(
      { length: 60 },
      () => `<w:p><w:r><w:t>words</w:t></w:r>${random(4) === 0 ? PAGE_END : ''}</w:p>`
    );
    const { blocks, version } = sharedBlocks(
      text.map((own) => `<w:sdt><w:sdtPr/><w:sdtContent>${own}</w:sdtContent></w:sdt>`).join('')
    );
    const inside = (control: OoxmlNode): OoxmlNode =>
      ((control as OoxmlElement).children[1] as OoxmlElement).children[0]!;
    // The same paragraphs, with and without the control around them.
    const held = new Set<number>();
    const session = createLayoutSession();
    for (let revision = 1; revision <= 12; revision += 1) {
      const toggled = random(blocks.length);
      if (!held.delete(toggled)) held.add(toggled);
      const from = random(3);
      const part = version(
        blocks.flatMap((own, at) => (at < from ? [] : [held.has(at) ? own : inside(own)]))
      );
      const read = ({ pages, contentControls }: SemanticLayout): string =>
        JSON.stringify([contentControls, pages.map((page) => page.contentControls)]);
      const kept = layoutSemanticDocument(part, revision, { ...options, session });
      shown += kept.contentControls?.length ?? 0;
      expect({ seed, revision, controls: read(kept) }).toEqual({
        seed,
        revision,
        controls: read(layoutSemanticDocument(part, revision, options)),
      });
    }
  }
  expect(shown).toBeGreaterThan(100);
});

test('a page that only looked at the line of a letter keeps its record', () => {
  const lines = Array.from(
    { length: 30 },
    (_, at) => `<w:p><w:r><w:t>line ${at}</w:t></w:r></w:p>`
  );
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>${lines.join('')}</w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const session = createLayoutSession();
  const before = layoutSemanticDocument(read.part, 1, { ...options, session });
  const first = before.pages[1]!.fragments[0]!;
  if (first.kind !== 'paragraph') throw new Error('not text');
  const typed = applyTreeOp(read.part, {
    op: 'insertText',
    paragraphId: first.paragraphId,
    offset: 0,
    text: 'x',
  });
  if (!typed.ok) throw new Error(typed.reason);
  const after = layoutSemanticDocument(typed.part, 2, { ...options, session });
  expect(after.pages.map((page, at) => page === before.pages[at])).toEqual(
    before.pages.map((_, at) => at !== 1)
  );
});
