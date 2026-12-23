// Paragraphs whose last lines wrap the picture of the next paragraph. A picture positioned against
// its paragraph moves whenever the text before it moves, so an edit near the top of such a chain
// moves every picture after it. The pages after the edit must be those of a fresh layout, and the
// pages before it must stay.

import { describe, expect, test } from 'bun:test';
import {
  WML_NAMESPACE_URI,
  type OoxmlNode,
  type OoxmlPart,
} from '../../store/package/ooxml-tree.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_PER_PT = 12700;
const COMPATIBILITY_MODE = 15;

const measurer = createFixedMeasurer(6, 14);

/** How the pictures of `picturesDocument` sit and vary. */
interface PictureOptions {
  /** The wrap distance above each picture, in points. */
  readonly distT?: number;
  /** Vary the text length and picture size from paragraph to paragraph. */
  readonly varied?: boolean;
}

/**
 * `count` paragraphs, each with a square-wrapped picture at its top and `words` repeats of some
 * text, the pictures `step` points apart across. With 22 or 17 repeats each paragraph is a little
 * taller than its picture, and the next paragraph's picture top touches its last line's bottom.
 * `distT` reaches each zone up past that edge, so the last lines wrap the next picture.
 */
function picturesDocument(
  count: number,
  words = 20,
  step = 150,
  { distT = 0, varied = false }: PictureOptions = {}
): string {
  const paragraphs: string[] = [];
  for (let index = 0; index < count; index += 1) {
    const id = index + 1;
    const x = (index % 3) * step * EMU_PER_PT;
    const size = (90 + (varied ? (index % 3) * 12 - 12 : 0)) * EMU_PER_PT;
    const repeats = varied ? words + ((index * 7) % 9) - 4 : words;
    paragraphs.push(
      '<w:p><w:r><w:drawing>' +
        `<wp:anchor distT="${distT * EMU_PER_PT}" distB="0" distL="114300" distR="114300" simplePos="0" behindDoc="0" locked="0" allowOverlap="1" layoutInCell="1" relativeHeight="${id}">` +
        '<wp:simplePos x="0" y="0"/>' +
        `<wp:positionH relativeFrom="column"><wp:posOffset>${x}</wp:posOffset></wp:positionH>` +
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
        `<wp:extent cx="${size}" cy="${size}"/>` +
        '<wp:wrapSquare wrapText="bothSides"/>' +
        `<wp:docPr id="${id}" name="pic ${id}"/>` +
        `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr>` +
        '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
        `<pic:spPr><a:xfrm><a:ext cx="${size}" cy="${size}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic>` +
        '</wp:anchor></w:drawing></w:r>' +
        `<w:r><w:t>${'words of text '.repeat(repeats)}</w:t></w:r></w:p>`
    );
  }
  return (
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}">` +
    `<w:body>${paragraphs.join('')}</w:body></w:document>`
  );
}

/** A node with these children: itself when they are its own, as an edit keeps what it leaves alone. */
function withChildren(node: Exclude<OoxmlNode, { kind: 'textValue' }>, children: OoxmlNode[]) {
  return children.every((child, at) => child === node.children[at])
    ? node
    : ({ ...node, children } as OoxmlNode);
}

/** The part with a page-break paragraph first, keeping every other node id. */
function withLeadingPageBreak(part: OoxmlPart): OoxmlPart {
  const lead = load(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}"><w:body><w:p><w:r><w:br w:type="page"/></w:r></w:p></w:body></w:document>`,
    '/word/lead.xml'
  );
  const find = (node: OoxmlNode): OoxmlNode | undefined =>
    node.kind === 'textValue'
      ? undefined
      : node.localName === 'p'
        ? node
        : node.children.map(find).find(Boolean);
  const paragraph = find(lead.root)!;
  const visit = (node: OoxmlNode): OoxmlNode => {
    if (node.kind === 'textValue') return node;
    if (node.localName === 'body') return { ...node, children: [paragraph, ...node.children] };
    return withChildren(node, node.children.map(visit));
  };
  return { ...part, root: visit(part.root) as OoxmlPart['root'] };
}

type Cache = ReturnType<typeof createParagraphLayoutCache>;

const layout = (
  part: OoxmlPart,
  revision: number,
  kept: { session?: ReturnType<typeof createLayoutSession>; cache?: Cache } = {}
) =>
  layoutSemanticDocument(part, revision, {
    measurer,
    compatibilityMode: COMPATIBILITY_MODE,
    inlineDrawingLayout: layoutContext(part),
    ...kept,
  });

/** The part with its `nth` body text doubled, keeping every node id. */
function withLongerText(source: OoxmlPart, nth: number): OoxmlPart {
  let seen = -1;
  const visit = (node: OoxmlNode, parent?: OoxmlNode): OoxmlNode => {
    if (node.kind === 'textValue') {
      if (parent?.kind !== 'text') return node;
      seen += 1;
      return seen === nth ? { ...node, value: node.value + node.value } : node;
    }
    return withChildren(
      node,
      node.children.map((child) => visit(child, node))
    );
  };
  return { ...source, root: visit(source.root) as OoxmlPart['root'] };
}

const overlapping = { distT: 3 } as const;

describe("wrap around the next paragraph's picture", () => {
  test('a page break above many pictures', () => {
    const part = load(picturesDocument(24));
    const session = createLayoutSession();
    layout(part, 1, { session });
    const edited = withLeadingPageBreak(part);
    expect(layout(edited, 2, { session }).pages).toEqual(layout(edited, 2).pages);
  });

  // Edits, with and without the break cache that the editor uses, on chains that touch, overlap,
  // and vary from paragraph to paragraph.
  const shapes: readonly [string, number, PictureOptions][] = [
    ['touching', 22, {}],
    ['touching, 17 words', 17, {}],
    ['overlapping', 22, overlapping],
    ['overlapping, varied', 22, { ...overlapping, varied: true }],
    ['varied', 18, { varied: true }],
  ];
  for (const cached of [false, true])
    for (const [name, words, options] of shapes)
      test(`edits of a chain: ${name}${cached ? ', with the break cache' : ''}`, () => {
        const part = load(picturesDocument(14, words, 150, options));
        const session = createLayoutSession();
        const kept = cached ? { session, cache: createParagraphLayoutCache() } : { session };
        layout(part, 1, kept);
        for (const [index, nth] of [3, 10].entries()) {
          const edited = withLongerText(part, nth);
          expect(layout(edited, 2 + index * 2, kept).pages).toEqual(layout(edited, 1).pages);
          layout(part, 3 + index * 2, kept);
        }
      });

  test('an edit near the end of a long chain keeps the pages before it', () => {
    const part = load(picturesDocument(48, 22, 150, overlapping));
    const session = createLayoutSession();
    const opened = layout(part, 1, { session });
    const edited = layout(withLongerText(part, 46), 2, { session });
    const kept = edited.pages.filter((page, at) => page === opened.pages[at]).length;
    expect(opened.pages.length).toBeGreaterThan(6);
    expect(kept).toBeGreaterThanOrEqual(opened.pages.length - 2);
  });

  test('an edit in balanced columns', () => {
    // A two-column section that a continuous section follows balances its last page.
    const geometry =
      '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" w:left="1440" w:header="720" w:footer="720" w:gutter="0"/>';
    const part = load(
      picturesDocument(16, 8, 40).replace(
        '</w:body>',
        `<w:p><w:pPr><w:sectPr>${geometry}<w:cols w:num="2" w:space="720"/></w:sectPr></w:pPr></w:p>` +
          `<w:p><w:r><w:t>After</w:t></w:r></w:p><w:sectPr><w:type w:val="continuous"/>${geometry}</w:sectPr></w:body>`
      )
    );
    const session = createLayoutSession();
    layout(part, 1, { session });
    const edited = withLongerText(part, 3);
    expect(layout(edited, 2, { session }).pages).toEqual(layout(edited, 1).pages);
  });
});
