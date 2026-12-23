// Pictures that wrap each other's text in a long chain. Each one moves the lines above the next,
// so the place of the last follows from all of them. The document must open whatever the chain is,
// with every picture once and no text under it, and an edit must end on the pages of a fresh
// layout (#1803).

import { describe, expect, test } from 'bun:test';
import {
  WML_NAMESPACE_URI,
  type OoxmlNode,
  type OoxmlPart,
} from '../../store/package/ooxml-tree.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import type { PageRecord } from '../semantic-records.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_PER_PT = 12700;

/**
 * `count` paragraphs, each a square-wrapped picture at its top and text a little taller than
 * the picture. `distT`, in points, reaches each picture's zone up past the bottom of the line
 * above it, so each paragraph's last lines wrap the next paragraph's picture.
 */
function pictureChain(count: number, distT = 0): string {
  const paragraphs: string[] = [];
  const size = 90 * EMU_PER_PT;
  const step = 150;
  const words = 22;
  for (let index = 0; index < count; index += 1) {
    const id = index + 1;
    paragraphs.push(
      '<w:p><w:r><w:drawing>' +
        `<wp:anchor distT="${distT * EMU_PER_PT}" distB="0" distL="114300" distR="114300" simplePos="0" behindDoc="0" locked="0" allowOverlap="1" layoutInCell="1" relativeHeight="${id}">` +
        '<wp:simplePos x="0" y="0"/>' +
        `<wp:positionH relativeFrom="column"><wp:posOffset>${(index % 3) * step * EMU_PER_PT}</wp:posOffset></wp:positionH>` +
        '<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV>' +
        `<wp:extent cx="${size}" cy="${size}"/>` +
        '<wp:wrapSquare wrapText="bothSides"/>' +
        `<wp:docPr id="${id}" name="pic ${id}"/>` +
        `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr>` +
        '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
        `<pic:spPr><a:xfrm><a:ext cx="${size}" cy="${size}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic>` +
        '</wp:anchor></w:drawing></w:r>' +
        `<w:r><w:t>${'words of text '.repeat(words)}</w:t></w:r></w:p>`
    );
  }
  return (
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}">` +
    `<w:body>${paragraphs.join('')}</w:body></w:document>`
  );
}

const part = load(pictureChain(24, 3));
const layout = (
  source: OoxmlPart,
  revision = 1,
  session?: ReturnType<typeof createLayoutSession>
) =>
  layoutSemanticDocument(source, revision, {
    measurer: createFixedMeasurer(6, 14),
    compatibilityMode: 15,
    inlineDrawingLayout: layoutContext(source),
    ...(session ? { session } : {}),
  });

/** The part with the text of its `nth` text node doubled, keeping every node id. */
function withLongerText(source: OoxmlPart, nth: number): OoxmlPart {
  let seen = -1;
  const visit = (node: OoxmlNode): OoxmlNode => {
    if (node.kind === 'textValue') {
      seen += 1;
      return seen === nth ? { ...node, value: node.value + node.value } : node;
    }
    return { ...node, children: node.children.map(visit) };
  };
  return { ...source, root: visit(source.root) as OoxmlPart['root'] };
}

/** Words that a picture of their page covers. */
const covered = ({ fragments, anchoredDrawings = [] }: PageRecord): string[] =>
  fragments
    .flatMap((fragment) => (fragment.kind === 'paragraph' ? fragment.lines : []))
    .flatMap(({ spans }) => spans)
    .filter(
      ({ text, box }) =>
        text.trim() !== '' &&
        anchoredDrawings.some(
          ({ x, y, width, height }) =>
            box.x < x + width - 0.5 &&
            box.x + box.width > x + 0.5 &&
            box.y < y + height - 0.5 &&
            box.y + box.height > y + 0.5
        )
    )
    .map(({ text }) => text);

describe('a chain of pictures that wrap the text before the next one', () => {
  test('keeps every picture once, clear of text, the same way every time', () => {
    const { pages } = layout(part, 1, createLayoutSession());
    expect(pages.length).toBeGreaterThanOrEqual(3);
    const drawings = pages.flatMap((page) => page.anchoredDrawings ?? []);
    expect(drawings).toHaveLength(24);
    expect(new Set(drawings.map((drawing) => drawing.drawingNodeId)).size).toBe(24);
    expect(pages.flatMap(covered)).toEqual([]);
    expect(layout(part).pages).toEqual(pages);
  }, 60_000);

  test('lays edits out as a fresh layout of the edited document', () => {
    const session = createLayoutSession();
    layout(part, 1, session);
    const edited = withLongerText(part, 20);
    expect(layout(edited, 2, session).pages).toEqual(layout(edited, 2).pages);
    const next = withLongerText(edited, 21);
    expect(layout(next, 3, session).pages).toEqual(layout(next, 3).pages);
  }, 60_000);
});
