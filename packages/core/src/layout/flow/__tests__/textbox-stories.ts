// Random documents with text boxes, beside the text and in a line, some in a cell. The boxes are
// DrawingML shapes, groups of two of them, and VML shapes. Each has a colour.

import { WML_NAMESPACE_URI as W } from '@docx-editor.dev/core/store';
import { layoutContext, load } from '../../__tests__/anchored-drawing-test-fixtures.ts';
import { createFixedMeasurer } from '../../index.ts';
import type { SemanticLayoutOptions } from '../../semantic-layout-options.ts';
import { randomFrom } from './toy-story.ts';

const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const WPS = 'http://schemas.microsoft.com/office/word/2010/wordprocessingShape';
const WPG = 'http://schemas.microsoft.com/office/word/2010/wordprocessingGroup';
const V = 'urn:schemas-microsoft-com:vml';
const EMU = 12_700;

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const paragraph = (runs: string): string =>
  `<w:p><w:pPr><w:spacing w:before="40" w:after="60"/></w:pPr>${runs}</w:p>`;
const cell = (content: string): string =>
  `<w:tbl><w:tblPr><w:tblW w:w="5000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="5000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="5000" w:type="dxa"/></w:tcPr>${content}</w:tc></w:tr></w:tbl>`;

interface Box {
  readonly wrap: 'inline' | 'square' | 'topAndBottom' | 'none';
  readonly x: number;
  readonly width: number;
  readonly height: number;
  /** The box takes the height of its text (`a:spAutoFit`, ECMA-376 Part 1, 21.1.2.1.4). */
  readonly fits: boolean;
}

/** One shape with text, at `x` in a group. */
function shape(content: string, { width, height, fits }: Box, x = 0): string {
  return (
    `<wps:wsp><wps:cNvSpPr txBox="1"/><wps:spPr><a:xfrm><a:off x="${x * EMU}" y="0"/><a:ext cx="${width * EMU}" cy="${height * EMU}"/></a:xfrm>` +
    `<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:solidFill><a:srgbClr val="DDEEFF"/></a:solidFill></wps:spPr>` +
    `<wps:txbx><w:txbxContent>${content}</w:txbxContent></wps:txbx>` +
    `<wps:bodyPr lIns="0" tIns="0" rIns="0" bIns="0">${fits ? '<a:spAutoFit/>' : ''}</wps:bodyPr></wps:wsp>`
  );
}

/** `v:rect` with `v:textbox` (ECMA-376 Part 4, 19.1.2). */
function legacyBox(content: string, { wrap, x, width, height, fits }: Box): string {
  const place =
    wrap === 'inline' ? '' : `position:absolute;margin-left:${x}pt;margin-top:0;z-index:1;`;
  return (
    `<w:r><w:pict><v:rect style="${place}width:${width}pt;height:${height}pt" fillcolor="#ddeeff">` +
    `<v:textbox inset="0,0,0,0"${fits ? ' style="mso-fit-shape-to-text:t"' : ''}><w:txbxContent>${content}</w:txbxContent></v:textbox></v:rect></w:pict></w:r>`
  );
}

/** A drawing of one shape, or of a group of two. */
function textbox(id: number, contents: readonly string[], box: Box): string {
  const { wrap, x, height } = box;
  const width = box.width * contents.length;
  const size = `cx="${width * EMU}" cy="${height * EMU}"`;
  const shapes = contents.map((content, at) => shape(content, box, at * box.width)).join('');
  const isGroup = contents.length > 1;
  const inside = isGroup
    ? `<wpg:wgp><wpg:cNvGrpSpPr/><wpg:grpSpPr><a:xfrm><a:off x="0" y="0"/><a:ext ${size}/><a:chOff x="0" y="0"/><a:chExt ${size}/></a:xfrm></wpg:grpSpPr>${shapes}</wpg:wgp>`
    : shapes;
  const graphic = `<wp:docPr id="${id}" name="b${id}"/><a:graphic><a:graphicData uri="${isGroup ? WPG : WPS}">${inside}</a:graphicData></a:graphic>`;
  if (wrap === 'inline')
    return `<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0"><wp:extent ${size}/>${graphic}</wp:inline></w:drawing></w:r>`;
  const around = {
    square: '<wp:wrapSquare wrapText="bothSides"/>',
    topAndBottom: '<wp:wrapTopAndBottom/>',
    none: '<wp:wrapNone/>',
  }[wrap];
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" behindDoc="0" locked="0" allowOverlap="1" layoutInCell="1" relativeHeight="${id}">` +
    `<wp:simplePos x="0" y="0"/><wp:positionH relativeFrom="column"><wp:posOffset>${x * EMU}</wp:posOffset></wp:positionH>` +
    `<wp:positionV relativeFrom="paragraph"><wp:posOffset>0</wp:posOffset></wp:positionV><wp:extent ${size}/>${around}${graphic}</wp:anchor></w:drawing></w:r>`
  );
}

export function textboxDocument(seed: number, compatibilityMode: number) {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const words = (count: number): string => run('some words '.repeat(count));
  let id = 0;
  const content = (): string => {
    const own = Array.from({ length: 1 + random(3) }, () => paragraph(words(1 + random(5)))).join(
      ''
    );
    return share(20) ? own + cell(paragraph(words(2))) + paragraph('') : own;
  };
  const box = (): string => {
    const own: Box = {
      wrap: (['inline', 'square', 'square', 'topAndBottom', 'none'] as const)[random(5)]!,
      x: random(100),
      width: 60 + random(6) * 15,
      height: 20 + random(5) * 12,
      fits: share(50),
    };
    id += 1;
    if (share(20)) return legacyBox(content(), own);
    if (share(25)) return textbox(id, [content(), content()], { ...own, width: 60, fits: false });
    return textbox(id, [content()], own);
  };
  const body = Array.from({ length: 5 + random(9) }, () => {
    const own = paragraph(
      words(random(4)) + (share(45) ? box() : '') + words(1 + random(14)) + (share(10) ? box() : '')
    );
    return share(15) ? cell(own) + paragraph('') : own;
  }).join('');
  const part = load(
    `<w:document xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:wps="${WPS}" xmlns:wpg="${WPG}" xmlns:v="${V}"><w:body>${body}</w:body></w:document>`
  );
  const options: SemanticLayoutOptions = {
    measurer: createFixedMeasurer(6, 14),
    geometry: { width: 300, height: 240, margin: { top: 15, bottom: 15, left: 10, right: 10 } },
    compatibilityMode,
    inlineDrawingLayout: layoutContext(part),
  };
  return { part, options };
}
