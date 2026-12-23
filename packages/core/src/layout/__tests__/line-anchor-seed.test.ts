// A picture whose `wp:positionV/@relativeFrom` is `line` (CT_PosV, ECMA-376 Part 1 §20.4.2.11;
// ST_RelFromV, §20.4.3.5) sits relative to the line that holds its anchor character. Its own
// wrap can move that line, so one paragraph can hold more than one placement that its lines
// confirm. An edit seeds the exclusion reflow with the zones of the previous pages. When the
// seeded pass moved a zone, the reflow from that seed stopped at a placement that a fresh layout
// of the same document never reaches. The warm pages then differed from the fresh pages.

import { describe, expect, test } from 'bun:test';
import {
  readOoxmlPart,
  TreeDocumentStore,
  type OoxmlPart,
  type TreeDocOp,
} from '../../store/index.ts';
import { createSessionBreakCache } from '../layout-cache.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import { buildStyleCascadeTable } from '../style-cascade.ts';
import { layoutContext, load } from './anchored-drawing-test-fixtures.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const EMU_PER_PT = 12700;
const measurer = createFixedMeasurer(6, 14);

function stylesPart(): OoxmlPart {
  const result = readOoxmlPart(
    `<w:styles xmlns:w="${W}"><w:docDefaults><w:pPrDefault><w:pPr>` +
      '<w:spacing w:before="120" w:after="160" w:line="240" w:lineRule="auto"/>' +
      '</w:pPr></w:pPrDefault></w:docDefaults>' +
      '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style>' +
      '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/></w:style>' +
      '</w:styles>',
    {
      name: '/word/styles.xml',
      contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml',
    }
  );
  if (!result.ok) throw new Error(result.reason);
  return result.part;
}
const styleCascade = buildStyleCascadeTable(stylesPart().root);

/** One wp:anchor (CT_Anchor, §20.4.2.3) picture. Positions and sizes are in points. */
interface Picture {
  readonly id: number;
  readonly x: number;
  readonly frameV: 'page' | 'line' | 'topMargin' | 'margin';
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly wrap: string;
}

const SQUARE = '<wp:wrapSquare wrapText="bothSides"/>';
const LARGEST = '<wp:wrapSquare wrapText="largest"/>';
const NONE = '<wp:wrapNone/>';

function picture(p: Picture): string {
  const emu = (pt: number) => Math.round(pt * EMU_PER_PT);
  return (
    '<w:r><w:drawing>' +
    `<wp:anchor distT="0" distB="0" distL="57150" distR="57150" simplePos="0" behindDoc="0" locked="0" layoutInCell="1" allowOverlap="1" relativeHeight="${p.id}">` +
    '<wp:simplePos x="0" y="0"/>' +
    `<wp:positionH relativeFrom="page"><wp:posOffset>${emu(p.x)}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="${p.frameV}"><wp:posOffset>${emu(p.y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent cx="${emu(p.width)}" cy="${emu(p.height)}"/>${p.wrap}<wp:docPr id="${p.id}" name="p${p.id}"/>` +
    `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${p.id}" name=""/><pic:cNvPicPr/></pic:nvPicPr>` +
    '<pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
    `<pic:spPr><a:xfrm><a:ext cx="${emu(p.width)}" cy="${emu(p.height)}"/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic>` +
    '</a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>'
  );
}

const words = (count: number): string => Array.from({ length: count }, () => 'word').join(' ');

/** Small sheets (300 x 260 pt, 18 pt margins) so that a few paragraphs fill pages. */
const SHEET =
  '<w:pgSz w:w="6000" w:h="5200"/>' +
  '<w:pgMar w:top="360" w:right="360" w:bottom="360" w:left="360" w:header="200" w:footer="200"/>';

function paragraph(o: {
  text: string;
  pictures?: readonly Picture[];
  tail?: string;
  sectPr?: string;
}): string {
  const pPr = o.sectPr ? `<w:pPr><w:sectPr>${o.sectPr}</w:sectPr></w:pPr>` : '';
  return (
    `<w:p>${pPr}<w:r><w:t xml:space="preserve">${o.text}</w:t></w:r>` +
    (o.pictures ?? []).map(picture).join('') +
    `<w:r><w:t xml:space="preserve">${o.tail ?? ''}</w:t></w:r></w:p>`
  );
}

function documentXml(paragraphs: readonly string[], finalColumns: number): string {
  return (
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}"><w:body>` +
    paragraphs.join('') +
    `<w:sectPr>${SHEET}<w:cols w:num="${finalColumns}" w:space="360"/></w:sectPr></w:body></w:document>`
  );
}

function lay(
  part: OoxmlPart,
  revision: number,
  warm?: {
    session: ReturnType<typeof createLayoutSession>;
    cache: ReturnType<typeof createSessionBreakCache<never>>;
  }
) {
  return layoutSemanticDocument(part, revision, {
    measurer,
    styleCascade,
    compatibilityMode: 15,
    inlineDrawingLayout: layoutContext(part),
    ...(warm ? { session: warm.session, cache: warm.cache, producer: 'fixed' } : {}),
  }).pages;
}

/** Lays out `xml` with a session, applies `op`, and returns the warm and the fresh pages. */
function warmAndFresh(xml: string, op: TreeDocOp) {
  const store = new TreeDocumentStore(load(xml));
  const warm = { session: createLayoutSession(), cache: createSessionBreakCache<never>('local') };
  lay(store.part, 1, warm);
  const applied = store.transact((tx) => tx.apply(op));
  if (!applied.ok) throw new Error('edit refused');
  return { warm: lay(store.part, 2, warm), fresh: lay(structuredClone(store.part), 2) };
}

const BODY = '/word/document.xml#0.0';

describe('line-relative picture placement after an edit', () => {
  test('a picture that changes from the line to the paragraph frame lays out as fresh', () => {
    // Two columns. Picture 4 follows the line of its anchor character, and the reflow from the
    // previous zones kept that line one line lower than a fresh layout puts it.
    const xml = documentXml(
      [
        paragraph({
          text: `P0 ${words(11)}.`,
          pictures: [
            { id: 1, x: 144, frameV: 'topMargin', y: 10, width: 77, height: 21, wrap: NONE },
          ],
          tail: ' more text after',
        }),
        paragraph({
          text: `P1 ${words(11)}.`,
          pictures: [{ id: 2, x: 96, frameV: 'line', y: 47, width: 167, height: 28, wrap: SQUARE }],
        }),
        paragraph({
          text: `P2 ${words(19)}.`,
          pictures: [{ id: 3, x: 10, frameV: 'page', y: 69, width: 118, height: 49, wrap: NONE }],
        }),
        paragraph({
          text: `P3 ${words(23)}.`,
          pictures: [{ id: 4, x: 43, frameV: 'line', y: 4, width: 198, height: 19, wrap: LARGEST }],
        }),
        paragraph({ text: `P4 ${words(19)}.` }),
        paragraph({ text: `P5 ${words(7)}.` }),
        paragraph({
          text: `P6 ${words(15)}.`,
          pictures: [
            { id: 5, x: 9, frameV: 'line', y: 55, width: 181, height: 17, wrap: SQUARE },
            { id: 6, x: 117, frameV: 'line', y: 48, width: 105, height: 52, wrap: SQUARE },
          ],
          tail: ' more text after',
        }),
      ],
      2
    );
    const { warm, fresh } = warmAndFresh(xml, {
      op: 'positionDrawing',
      drawingNodeId: `${BODY}.1.1.0`,
      position: { relativeToV: 'paragraph' },
    });
    expect(Bun.deepEquals(warm, fresh)).toBe(true);
  });

  test('typing before a section whose fresh reflow cycles lays out as fresh', () => {
    // The second section holds a page-framed picture and a line-relative picture in one
    // paragraph. A fresh reflow cycles between two pages for them. The resettle from a seed
    // that kept the page-framed zone reached a third placement.
    const xml = documentXml(
      [
        paragraph({
          text: `P0 x${words(3)} x${words(14)}.`,
          tail: ' more text after',
        }),
        paragraph({ text: `P1 ${words(7)}.`, tail: ' more text after' }),
        paragraph({
          text: `Por ${words(13)}.`,
          sectPr: `<w:type w:val="continuous"/>${SHEET}<w:cols w:num="2" w:space="360"/>`,
        }),
        paragraph({ text: `Pxd ${words(13)}.` }),
        paragraph({ text: `Px4 ${words(14)}.`, tail: ' more text after' }),
        paragraph({
          text: `Pword word word ord ${words(20)}.`,
          pictures: [
            { id: 1, x: 44, frameV: 'page', y: 85, width: 94, height: 25, wrap: LARGEST },
            { id: 2, x: 91, frameV: 'line', y: 40, width: 85, height: 34, wrap: LARGEST },
          ],
          tail: ' more text after',
        }),
        paragraph({ text: `P6 w${words(20)}.` }),
      ],
      1
    );
    const { warm, fresh } = warmAndFresh(xml, {
      op: 'insertText',
      paragraphId: `${BODY}.4`,
      offset: 1,
      text: 'word word word ',
    });
    expect(Bun.deepEquals(warm, fresh)).toBe(true);
  });
});

const textsOn = ({ fragments }: ReturnType<typeof lay>[number]): string[] =>
  fragments.flatMap((fragment) =>
    fragment.kind === 'paragraph'
      ? [fragment.lines.flatMap(({ spans }) => spans.map(({ text }) => text)).join('')]
      : []
  );

describe('overlapping picture wraps on adjacent pages', () => {
  test('a deletion that nearly pulls a picture to the previous page lays out as fresh', () => {
    // On the first page the top-and-bottom picture would push its own anchor to the next one. It
    // stands with its anchor there, and never over the text of the page before.
    const xml = documentXml(
      [
        paragraph({ text: `Px0 ${words(7)}.` }),
        paragraph({
          text: `P1 ${words(6)}.`,
          pictures: [
            { id: 1, x: 14, frameV: 'topMargin', y: 9, width: 79, height: 52, wrap: LARGEST },
          ],
        }),
        paragraph({ text: `P2 ${words(6)}.` }),
        paragraph({
          text: `P3 ${words(15)}.`,
          pictures: [
            { id: 4, x: 80, frameV: 'topMargin', y: 108, width: 69, height: 32, wrap: SQUARE },
          ],
        }),
        paragraph({ text: `P4 ${words(16)}.` }),
        paragraph({
          text: `P5rd ${words(8)}.`,
          pictures: [
            {
              id: 5,
              x: 106,
              frameV: 'margin',
              y: 114,
              width: 199,
              height: 25,
              wrap: '<wp:wrapTopAndBottom/>',
            },
          ],
        }),
        paragraph({ text: `P6 ${words(14)}.`, tail: ' more text after' }),
      ],
      1
    );
    const { warm, fresh } = warmAndFresh(xml, {
      op: 'deleteText',
      paragraphId: `${BODY}.4`,
      start: 2,
      end: 8,
    });
    expect(fresh.map((page) => page.anchoredDrawings?.length ?? 0)).toEqual([2, 1]);
    const picture = fresh[1]!.anchoredDrawings![0]!;
    for (const { kind, box } of fresh[1]!.fragments) {
      expect(kind).toBe('paragraph');
      expect(box.y + box.height <= picture.y || box.y >= picture.y + picture.height).toBe(true);
    }
    expect(textsOn(fresh[1]!)[0]).toStartWith('P5rd');
    expect(Bun.deepEquals(warm, fresh)).toBe(true);
  });
});
