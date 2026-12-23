// Stories with drawings, filled and laid out by the old driver, as comparable parts.

import { spaceBeside } from '../../../../boxes/neighbour-spacing.ts';
import type { ParagraphBox } from '../../../../boxes/paragraph-boxes.ts';
import { bodyAnchorFrameBase } from '../../../../body-flow-helpers.ts';
import { layoutContext, load } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { anchoredDrawingAtomsInParagraph } from '../../../../drawing-atom-walk.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../../index.ts';
import { paragraphOrderForWrap } from '../../../../paragraph-document-order.ts';
import { resolveSectionColumns } from '../../../../section-columns.ts';
import { DEFAULT_SECTION_PROPERTIES } from '../../../../section-properties.ts';
import type { SectionPrepass } from '../../../../section-prepass-types.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';
import { endsFlow, type FlowToken } from '../../../flow-token.ts';
import type { BlockCursor, FlowBlock, FlowFacts, PlacedBox } from '../../../page-filler.ts';
import { BlockReader } from '../../block-reader.ts';
import { fillRegions } from '../../columns/regions.ts';
import { columnFiller } from '../../fill-column.ts';
import { fillBesideDrawings, type PlacedDrawing } from '../drawing-room.ts';
import type { FloatLayout } from '../float-layout.ts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

const measurer = createFixedMeasurer(6, 14);
const geometry = {
  width: 320,
  height: 240,
  margin: { top: 20, right: 20, bottom: 20, left: 20 },
};
const TEXT = { width: 280, height: 200 };

export interface Picture {
  readonly wrap: 'square' | 'topAndBottom' | 'none';
  readonly side?: 'bothSides' | 'left' | 'right' | 'largest';
  readonly from: 'paragraph' | 'margin' | 'page' | 'line';
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
  readonly overlap?: boolean;
}

const emu = (pt: number): number => Math.round(pt * 12_700);

export function picture(
  id: number,
  { side = 'bothSides', overlap = true, ...at }: Picture
): string {
  const wrap = {
    square: `<wp:wrapSquare wrapText="${side}"/>`,
    topAndBottom: '<wp:wrapTopAndBottom/>',
    none: '<wp:wrapNone/>',
  }[at.wrap];
  const size = `cx="${emu(at.width)}" cy="${emu(at.height)}"`;
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" behindDoc="0" locked="0" allowOverlap="${overlap ? 1 : 0}" layoutInCell="1" relativeHeight="${id}">` +
    '<wp:simplePos x="0" y="0"/>' +
    `<wp:positionH relativeFrom="column"><wp:posOffset>${emu(at.x)}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="${at.from}"><wp:posOffset>${emu(at.y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent ${size}/>${wrap}<wp:docPr id="${id}" name="p${id}"/>` +
    `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  );
}

export const words = (count: number): string =>
  `<w:r><w:t xml:space="preserve">${'words of text '.repeat(count)}</w:t></w:r>`;

export const paragraph = (content: string, properties = ''): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;

const round = (value: number): number => Math.round(value * 1000) / 1000;

export function bothWays(body: string, compatibilityMode: number) {
  const part = load(
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
  );
  const session = createLayoutSession();
  const drawings = layoutContext(part);
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    geometry,
    session,
    compatibilityMode,
    inlineDrawingLayout: drawings,
    comparedDriver: true,
  });
  const { prepared, paragraphDocumentOrder } = session.prepass as SectionPrepass;
  const { paragraphs } = session.boxes!;
  const entries = prepared.map((entry) => {
    if (entry.kind !== 'paragraph') throw new Error('Paragraphs only');
    return entry;
  });
  const boxes: ParagraphBox[] = entries.map((entry) => paragraphs.boxOf(entry));
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks: readonly FlowBlock[] = boxes.map((box, at) => ({
    id: box.input.block,
    box,
    space: spaceBeside(
      boxes[at - 1]?.profile.rules,
      box.profile.rules,
      boxes[at + 1]?.profile.rules,
      { spacesAddUp: false, opensDocument: at === 0 }
    ),
    section: 'section',
    opensSection: at === 0,
    closesSection: at === boxes.length - 1,
  }));
  const positions = new Map(blocks.map(({ id }, at) => [id, at]));
  const anchors = new Map(
    entries.flatMap((entry, at) =>
      anchoredDrawingAtomsInParagraph(entry.paragraph, drawings).map(
        (atom) => [atom.projection.drawingNodeId, at] as const
      )
    )
  );
  const anchorIds = new Map([...anchors].map(([drawing, at]) => [drawing, blocks[at]!.id]));
  const columns = resolveSectionColumns(DEFAULT_SECTION_PROPERTIES.columns, TEXT.width);
  const layoutOf = (page: number): FloatLayout => ({
    context: paragraphs.inputs.context,
    positionOf: (block) => positions.get(block) ?? -1,
    blockAt: (position) => entries[position],
    paragraphAt: (position) => entries[position],
    anchorOf: (drawing) => anchors.get(drawing),
    order: paragraphOrderForWrap(
      paragraphDocumentOrder,
      prepared,
      TEXT.width,
      undefined,
      paragraphs.inputs.context.displayMode,
      undefined,
      compatibilityMode
    ),
    columns,
    contentWidth: TEXT.width,
    frame: (bottom) =>
      bodyAnchorFrameBase({
        pageNumber: page,
        onPageParityRead: () => undefined,
        geometry,
        insets: { top: 20, bottom: 20, height: TEXT.height },
        contentWidth: TEXT.width,
        contentHeight: bottom,
        ownerPartName: '/word/document.xml',
        compatibilityMode,
      }),
    standing: [],
  });
  const unread = (): never => {
    throw new Error('Not read');
  };
  const facts: FlowFacts = {
    section: () => ({
      columns: [{ x: 0, width: TEXT.width }],
      separator: false,
      left: 20,
      sharesSheet: false,
      balances: false,
    }),
    before: unread,
    anchorOfPositionedTable: unread,
    keepChainHoldsAnchor: unread,
    hostedTables: unread,
    sectionMarkRun: unread,
  };
  const run = columnFiller(rules);
  const pages: {
    placed: readonly PlacedBox[];
    floats: readonly PlacedDrawing[];
    barred: readonly string[];
  }[] = [];
  let start: FlowToken = {
    at: { block: blocks[0]!.id, offset: 0 },
    spaceAfter: 0,
    opensSection: true,
    notes: [],
    floats: [],
  };
  while (!endsFlow(start)) {
    const first = start.at ? positions.get(start.at.block)! : blocks.length;
    let current = first - 1;
    const cursor: BlockCursor = {
      before: blocks[current],
      peek: (ahead) => blocks[current + ahead],
      next: () => blocks[(current += 1)],
      facts,
    };
    const reader = new BlockReader(cursor);
    const page = fillBesideDrawings(
      layoutOf(pages.length + 1),
      start.floats,
      TEXT.height,
      null,
      (floats) =>
        fillRegions(
          run,
          start,
          reader,
          { section: 'section', bottom: TEXT.height },
          { notes: null, floats }
        )
    );
    pages.push({ placed: page.text.placed, floats: page.placed, barred: page.barred });
    if (pages.length > blocks.length * 20) throw new Error('The filler makes no progress');
    start = { ...page.text.end, floats: page.rest };
  }
  const ends = new Map(
    boxes.map(({ input, profile }) => [input.block, profile.lines.offsets.at(-1)!])
  );
  const wrapOf = (drawing: string) => drawings.projectionForAtom?.(drawing)?.wrap;
  const wraps = (drawing: string): boolean => {
    const wrap = wrapOf(drawing);
    return wrap === 'square' || wrap === 'topAndBottom';
  };
  const oldPageOf = new Map(
    layout.pages.flatMap(({ anchoredDrawings = [] }, page) =>
      anchoredDrawings.map(({ drawingNodeId }) => [drawingNodeId, page] as const)
    )
  );
  type Box = Record<'x' | 'y' | 'width' | 'height', number>;
  type Text = Box & { readonly block: string };
  /**
   * Whether one of the pictures lies over text that has to wrap around it. The lines of its own
   * paragraph above the anchor do not: the wrap rules leave them where they are.
   */
  const lieOver = (pictures: readonly (Box & { readonly id: string })[], text: readonly Text[]) =>
    pictures.some(
      ({ id, x, y, width, height }) =>
        wraps(id) &&
        text.some(
          (span) =>
            span.width > 0 &&
            span.block !== anchorIds.get(id) &&
            (wrapOf(id) === 'topAndBottom' ||
              (span.x < x + width - 0.02 && span.x + span.width > x + 0.02)) &&
            span.y < y + height - 0.02 &&
            span.y + span.height > y + 0.02
        )
    );
  /** On this page of the new flow a picture lies over text. */
  const filledCoversText = (page: number): boolean => {
    const { placed, floats } = pages[page]!;
    const text = placed.flatMap((part) => {
      const at = positions.get(part.block)!;
      const broken = part.beside?.broken ?? paragraphs.linesOf(boxes[at]!, entries[at]!);
      const spans: Text[] = [];
      let y = part.y + part.spaceBefore + part.ruleRoom;
      const from = broken.findIndex(({ start: offset }) => offset === part.from.offset);
      for (let line = from; line < broken.length; line += 1) {
        const { start: offset, height, spans: own } = broken[line]!;
        if (part.to && offset >= part.to.offset) break;
        if (line > from) y += part.beside?.skips?.[line] ?? 0;
        for (const { box } of own)
          spans.push({ block: part.block, x: box.x, width: box.width, y, height });
        y += height;
      }
      return spans;
    });
    return lieOver(
      floats.map(({ id, x, y, record: { width, height } }) => ({ id, x, y, width, height })),
      text
    );
  };
  /** On this page of the old driver a wrapping picture lies over text. */
  const coversText = (page: number): boolean => {
    const { fragments, anchoredDrawings = [] } = layout.pages[page]!;
    const spans = fragments.flatMap((fragment) =>
      fragment.kind === 'paragraph'
        ? fragment.lines.flatMap((line) =>
            line.spans.map(({ box }) => ({
              ...box,
              block: fragment.paragraphId,
              y: line.box.y,
              height: line.box.height,
            }))
          )
        : []
    );
    return lieOver(
      anchoredDrawings.map(({ drawingNodeId: id, x, y, width, height }) => ({
        id,
        x,
        y,
        width,
        height,
      })),
      spans
    );
  };
  /** Pictures that stand on the next page, but whose band crosses this page's text. */
  const leavesGap = (page: number): boolean =>
    (layout.pages[page + 1]?.anchoredDrawings ?? []).some(
      ({ drawingNodeId }) =>
        wraps(drawingNodeId) &&
        oldPageOf.get(drawingNodeId) === page + 1 &&
        pages[page]?.barred.includes(anchorIds.get(drawingNodeId)!)
    );
  return {
    filledCoversText,
    coversText,
    leavesGap,
    old: layout.pages.map(({ fragments, anchoredDrawings = [] }) => ({
      text: fragments.map((fragment) => {
        if (fragment.kind !== 'paragraph') throw new Error('Paragraphs only');
        const { paragraphId, range, lines } = fragment;
        return [paragraphId, range.start, range.end, ...lines.map(({ box }) => round(box.y))];
      }),
      drawings: anchoredDrawings
        .map(({ drawingNodeId, x, y }) => [drawingNodeId, round(x), round(y)])
        .sort((left, right) => (left[0]! < right[0]! ? -1 : 1)),
    })),
    filled: pages.map(({ placed, floats }) => ({
      text: placed.map((part) => {
        const box = boxes[positions.get(part.block)!]!.profile.lines;
        const { lines, skips } = part.beside ?? { lines: box, skips: null };
        const from = lines.offsets.indexOf(part.from.offset);
        const to = part.to ? lines.offsets.indexOf(part.to.offset) : lines.heights.length;
        const tops: number[] = [];
        let y = part.y + part.spaceBefore + part.ruleRoom;
        for (let line = from; line < to; line += 1) {
          if (line > from) y += skips?.[line] ?? 0;
          tops.push(round(y));
          y += lines.heights[line]!;
        }
        return [part.block, part.from.offset, part.to?.offset ?? ends.get(part.block)!, ...tops];
      }),
      drawings: floats
        .map(({ id, x, y }) => [id, round(x), round(y)])
        .sort((left, right) => (left[0]! < right[0]! ? -1 : 1)),
    })),
  };
}

/** Paragraphs of text, some with a picture. `kinds` says which pictures may occur. */
export function randomStory(seed: number, kinds: readonly ('after' | 'back' | 'fixed')[]): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  let id = 0;
  const randomPicture = (): string => {
    const kind = kinds[random(kinds.length)]!;
    const wrap = (['square', 'square', 'topAndBottom', 'none'] as const)[random(4)]!;
    const width = 40 + random(8) * 15;
    return picture((id += 1), {
      wrap,
      from: kind === 'fixed' ? (share(50) ? 'margin' : 'page') : 'paragraph',
      x: share(50) ? 0 : random(280 - width),
      y: kind === 'fixed' ? 20 + random(140) : kind === 'back' ? -random(50) : random(30),
      width,
      height: 20 + random(5) * 15,
    });
  };
  return Array.from({ length: 3 + random(9) }, () => {
    const properties = [
      share(10) ? '<w:keepLines/>' : '',
      share(15) ? '<w:widowControl w:val="0"/>' : '',
      `<w:spacing w:before="${random(3) * 60}" w:after="${random(4) * 60}"/>`,
    ].join('');
    const holds = share(35);
    const lead = holds && share(40) ? words(1 + random(8)) : '';
    return paragraph(`${lead}${holds ? randomPicture() : ''}${words(1 + random(14))}`, properties);
  }).join('');
}
