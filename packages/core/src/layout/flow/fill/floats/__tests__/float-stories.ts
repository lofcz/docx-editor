// Stories with pictures on small pages.

import { layoutContext, load } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { createFixedMeasurer } from '../../../../index.ts';
import type { SemanticLayoutOptions } from '../../../../semantic-layout-options.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';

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

export function pictureDocument(body: string, compatibilityMode: number) {
  const part = load(
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}"><w:body>${body}</w:body></w:document>`
  );
  const options: SemanticLayoutOptions = {
    measurer,
    geometry,
    compatibilityMode,
    inlineDrawingLayout: layoutContext(part),
  };
  return { part, options };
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
