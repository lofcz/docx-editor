// A floating drawing parked over a table, for testing PROBE-VERSUS-PLACEMENT DIVERGENCE.
//
// Table pagination measures a row twice. `measureRowHeight` probes it at `y = 0` with
// `pageExclusionZones` stripped — deliberately, because a probe has no page position and a
// float near the top of the page would otherwise wrap text in a row that sits far below it.
// The placing pass then runs at the row's true top and applies whichever wrap bands really
// cross it. So a row can be TALLER when placed than anything measured it to be.
//
// Every decision table pagination takes from a measurement — will this row fit the band, may
// this merge be sized as a span, is this fragment complete — is one that divergence can
// invalidate after the fact. Four consecutive review rounds on the `w:vMerge` span work
// turned up a high or a medium whose trigger was exactly this, and none of them could be
// reproduced, because nothing in the repo could put a float over a table.
//
// This puts one there. A test says "cover exactly this strip of the page", and the harness writes
// a picture or a text frame of that size at that place into the document, so the page holds it
// like any other float.
//
// Reach for it when a change makes table layout depend on a measurement, and write the test
// that asks what happens when the measurement was wrong.

import type { ExclusionZone } from '../drawing-exclusion.ts';
import { serializeOoxmlPart } from '../../store/index.ts';
import {
  readOoxmlPart,
  type OoxmlElement,
  type OoxmlPart,
} from '../../store/package/ooxml-tree.ts';
import { createFixedMeasurer, layoutSemanticDocument } from '../semantic-layout.ts';
import type { PageGeometry, SemanticLayout } from '../semantic-records.ts';
import type { SemanticLayoutOptions } from '../semantic-layout-options.ts';
import { layoutContext, load, squareAnchorAtLeft } from './anchored-drawing-test-fixtures.ts';

export const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

/** 80pt of content box and a 14pt line, so every height in a test is checkable by hand. */
export const TINY_PAGE: PageGeometry = {
  width: 200,
  height: 100,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};

/** Content box of {@link TINY_PAGE}, in the page-content coordinates zones are stated in. */
export const TINY_CONTENT = Object.freeze({ width: 180, height: 80 });

export function loadBody(bodyXml: string): OoxmlPart {
  const xml = `<w:document xmlns:w="${W}"><w:body>${bodyXml}</w:body></w:document>`;
  const result = readOoxmlPart(xml, { name: '/word/document.xml', contentType: 'app/xml' });
  if (!result.ok) throw new Error(`part read failed: ${result.reason}`);
  return result.part;
}

const NO_INSETS = Object.freeze({ top: 0, right: 0, bottom: 0, left: 0 });

/**
 * A square-wrap band covering `[left, left + width)` by `[top, top + height)` of the page
 * content box, anchored to `anchorParagraphId`.
 *
 * The anchor decides WHERE the band starts applying: layout drops a zone for any paragraph
 * that comes before its anchor in document order, so anchor it to something ahead of the
 * table (the first body paragraph) for the band to reach the table's cells.
 */
export function squareWrapZone(options: {
  readonly anchorParagraphId: string;
  readonly top: number;
  readonly height: number;
  readonly left: number;
  readonly width: number;
  readonly contentWidth?: number;
  readonly drawingNodeId?: string;
}): ExclusionZone {
  const contentRight = options.contentWidth ?? TINY_CONTENT.width;
  const bounds = Object.freeze({
    x: options.left,
    y: options.top,
    width: options.width,
    height: options.height,
  });
  return Object.freeze({
    drawingNodeId: options.drawingNodeId ?? 'float-1',
    anchorParagraphId: options.anchorParagraphId,
    anchorModelStart: 0,
    sourceOrder: 0,
    paintLayer: 'inFront' as const,
    relativeHeight: 0,
    allowOverlap: true,
    columnIndex: 0,
    y: options.top,
    verticalBand: bounds,
    input: Object.freeze({
      mode: 'square' as const,
      contentBounds: bounds,
      polygon: null,
      clipPolygon: null,
      wrapDistances: NO_INSETS,
      effectInsets: NO_INSETS,
      textSide: 'bothSides' as const,
      contentLeft: 0,
      contentRight,
    }),
  });
}

const element = (node: OoxmlElement['children'][number] | undefined): OoxmlElement => {
  if (!node || node.kind === 'textValue') throw new Error('expected an element');
  return node;
};

const loadBodyParagraph = () => element(loadBody('<w:p/>').root.children[0]).children[0];

/** The run of a picture that covers the band, at its place in the page content box. */
function pictureOver({
  verticalBand: { x, y, width, height },
  input,
}: ExclusionZone): OoxmlElement {
  const emu = (points: number) => Math.round(points * 12_700);
  const at = (axis: string, from: string, offset: number) => [
    `${axis} relativeFrom="${from}"><wp:posOffset>0<`,
    `${axis} relativeFrom="margin"><wp:posOffset>${emu(offset)}<`,
  ];
  let xml = squareAnchorAtLeft({ text: '' });
  for (const [from, to] of [
    at('positionH', 'column', x),
    at('positionV', 'paragraph', y),
    ['cx="1828800"', `cx="${emu(width)}"`],
    ['cy="914400"', `cy="${emu(height)}"`],
    ['wrapText="bothSides"', `wrapText="${input.textSide}"`],
    ...(['top', 'bottom', 'left', 'right'] as const).map((side) => {
      const name = `dist${side[0]!.toUpperCase()}`;
      return [`${name}="0"`, `${name}="${emu(input.wrapDistances[side])}"`];
    }),
  ] as const)
    xml = xml.replaceAll(from!, to!);
  if (input.polygon) {
    // The outline is written in shares of the picture (20.4.2.16 `wp:wrapPolygon`).
    const point = (name: string, at: { readonly x: number; readonly y: number }) =>
      `<wp:${name} x="${Math.round(((at.x - x) / width) * 21_600)}" y="${Math.round(((at.y - y) / height) * 21_600)}"/>`;
    const [first, ...others] = input.polygon;
    const outline = `<wp:wrapPolygon edited="1">${point('start', first!)}${others.map((at) => point('lineTo', at)).join('')}</wp:wrapPolygon>`;
    const name = input.mode === 'through' ? 'wrapThrough' : 'wrapTight';
    xml = xml.replace(/<wp:wrapSquare ([^>]*)\/>/, `<wp:${name} $1>${outline}</wp:${name}>`);
  }
  return element(element(element(load(xml).root.children[0]).children[0]).children[0]);
}

/** The paragraph of a text frame that covers the band. */
function frameOver({ verticalBand: { x, y, width, height } }: ExclusionZone): OoxmlElement {
  const twips = (points: number) => Math.round(points * 20);
  const frame =
    `<w:framePr w:w="${twips(width)}" w:h="${twips(height)}" w:hRule="exact" w:wrap="around"` +
    ` w:hAnchor="margin" w:vAnchor="margin" w:x="${twips(x)}" w:y="${twips(y)}"/>`;
  return element(
    element(loadBody(`<w:p><w:pPr>${frame}</w:pPr><w:r><w:t>f</w:t></w:r></w:p>`).root.children[0])
      .children[0]
  );
}

/** A positioned table of one empty cell that covers the band. */
function tableOver({ verticalBand: { x, y, width, height } }: ExclusionZone): OoxmlElement {
  const twips = (points: number) => Math.round(points * 20);
  // The places of a table count from one twip: 1 is the margin itself.
  const at = `w:tblpX="${twips(x) + 1}" w:tblpY="${twips(y) + 1}"`;
  const none = ['left', 'right'].map((side) => `<w:${side} w:w="0" w:type="dxa"/>`).join('');
  return element(
    element(
      loadBody(
        `<w:tbl><w:tblPr><w:tblpPr w:leftFromText="0" w:rightFromText="0" w:horzAnchor="margin" w:vertAnchor="margin" ${at}/>` +
          `<w:tblW w:w="${twips(width)}" w:type="dxa"/><w:tblLayout w:type="fixed"/><w:tblCellMar>${none}</w:tblCellMar></w:tblPr>` +
          `<w:tblGrid><w:gridCol w:w="${twips(width)}"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="${twips(height)}" w:hRule="exact"/></w:trPr><w:tc><w:p/></w:tc></w:tr></w:tbl>`
      ).root.children[0]
    ).children[0]
  );
}

/** `part` with a float over each band, anchored where the band says. */
function withFloats(part: OoxmlPart, zones: readonly ExclusionZone[]): OoxmlPart {
  if (zones.length === 0) return part;
  const body = element(part.root.children[0]);
  const children = body.children.flatMap((child) => {
    const own = zones.filter(({ anchorParagraphId }) => anchorParagraphId === child.id);
    if (own.length === 0) return [child];
    const of = (kind: ExclusionZone['sourceKind']) =>
      own.filter(({ sourceKind }) => sourceKind === kind);
    const paragraph = element(child);
    const pictures = of(undefined).map(pictureOver);
    const tables = of('table').map(tableOver);
    // A text frame belongs to the block after it. Pictures and tables stand after the paragraph, so
    // it keeps its id: their band is placed by the page and reaches the lines above it too. Each
    // table needs a paragraph to stand at.
    return [
      ...of('frame').map(frameOver),
      { ...paragraph, children: [...paragraph.children, ...pictures] },
      ...tables.flatMap((table) => [table, element(loadBodyParagraph())]),
    ];
  });
  const root = { ...part.root, children: [{ ...body, children }] };
  return load(serializeOoxmlPart({ ...part, root } as OoxmlPart));
}

/** `part` with a float over each band, and the drawings that a layout of it needs. */
export function underFloats(
  part: OoxmlPart,
  zones: readonly ExclusionZone[]
): { readonly part: OoxmlPart } & Required<Pick<SemanticLayoutOptions, 'inlineDrawingLayout'>> {
  const source = withFloats(part, zones);
  return { part: source, inlineDrawingLayout: layoutContext(source) };
}

/** Lay `part` out on {@link TINY_PAGE} with `zonesByPage` covering the given page (0-based). */
export function layoutUnderFloat(
  part: OoxmlPart,
  zonesByPage: ReadonlyMap<number, readonly ExclusionZone[]>,
  geometry: PageGeometry = TINY_PAGE,
  options: Omit<Partial<SemanticLayoutOptions>, 'geometry' | 'inlineDrawingLayout'> = {}
): SemanticLayout {
  const { part: source, inlineDrawingLayout } = underFloats(part, [...zonesByPage.values()].flat());
  return layoutSemanticDocument(source, 0, {
    measurer: createFixedMeasurer(),
    ...options,
    geometry,
    inlineDrawingLayout,
  });
}

/** The same document with no float at all: the layout every assertion compares against. */
export function layoutWithoutFloat(
  part: OoxmlPart,
  geometry: PageGeometry = TINY_PAGE
): SemanticLayout {
  return layoutUnderFloat(part, new Map(), geometry);
}
