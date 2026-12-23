// Random documents with text frames and drop caps, for the layout entry.

import { layoutContext, load } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import { createFixedMeasurer } from '../../../../index.ts';
import type { SemanticLayoutOptions } from '../../../../semantic-layout-options.ts';
import { picture } from './float-stories.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const DRAWING = [
  'xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"',
  'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"',
  'xmlns:pic="http://schemas.openxmlformats.org/drawingml/2006/picture"',
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"',
].join(' ');
const measurer = createFixedMeasurer(6, 14);
const PAGE =
  '<w:pgSz w:w="6400" w:h="4800"/><w:pgMar w:top="400" w:right="400" w:bottom="400" w:left="400" w:header="0" w:footer="0" w:gutter="0"/>';

export interface Wanted {
  /** What frames measure their height from. */
  readonly from: 'text' | 'page' | 'both';
  readonly caps?: boolean;
  readonly tables?: boolean;
  /** Pictures beside the text, or anchored in the cells of tables too. */
  readonly pictures?: 'text' | 'cells';
  readonly noFrames?: boolean;
  readonly sections?: boolean;
}

const run = (text: string, size = ''): string =>
  `<w:r>${size}<w:t xml:space="preserve">${text}</w:t></w:r>`;
const words = (count: number): string => run('words of text '.repeat(count));
const paragraph = (content: string, properties = ''): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;

export function document(body: string, compatibilityMode: number) {
  const part = load(
    `<w:document xmlns:w="${W}" ${DRAWING}><w:body>${body}<w:sectPr>${PAGE}</w:sectPr></w:body></w:document>`
  );
  const options: SemanticLayoutOptions = {
    measurer,
    compatibilityMode,
    inlineDrawingLayout: layoutContext(part),
  };
  return { part, options };
}

export function randomBody(
  seed: number,
  { from, caps, tables, sections, pictures, noFrames }: Wanted
): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const one = <T>(...of: readonly T[]): T => of[random(of.length)]!;
  const spacing = (): string =>
    `<w:spacing w:before="${random(3) * 60}" w:after="${random(4) * 60}"/>`;
  const border = (): string =>
    share(15)
      ? '<w:pBdr><w:top w:val="single" w:sz="8" w:space="2"/><w:bottom w:val="single" w:sz="8" w:space="2"/></w:pBdr>'
      : '';

  const frame = (): string => {
    const vertical =
      from === 'both'
        ? one('text', 'page', 'margin')
        : from === 'page'
          ? one('page', 'margin')
          : 'text';
    const properties =
      `<w:framePr ${share(80) ? `w:w="${1000 + random(4) * 700}"` : ''} ${share(30) ? `w:h="${400 + random(4) * 300}" w:hRule="${one('exact', 'atLeast')}"` : ''} w:hSpace="${random(3) * 60}" w:vSpace="${random(3) * 40}" w:wrap="${one('around', 'around', 'auto', 'notBeside', 'none')}" w:vAnchor="${vertical}" w:hAnchor="${one('text', 'margin', 'page')}" ` +
      (share(30)
        ? `w:xAlign="${one('left', 'center', 'right', 'inside', 'outside')}"`
        : `w:x="${1 + random(40) * 100}"`) +
      ` w:y="${vertical === 'text' ? 1 + random(6) * 80 - (share(20) ? 400 : 0) : 200 + random(12) * 300}"/>`;
    return Array.from({ length: share(25) ? 2 : 1 }, () =>
      paragraph(words(1 + random(4)), properties + border() + spacing())
    ).join('');
  };
  const cap = (): string =>
    paragraph(
      run('W', '<w:rPr><w:sz w:val="80"/></w:rPr>'),
      `<w:keepNext/><w:framePr w:dropCap="${one('drop', 'drop', 'margin')}" w:lines="3" w:wrap="around" w:vAnchor="text" w:hAnchor="${one('text', 'page')}"/><w:spacing w:line="760" w:lineRule="exact"/>`
    );
  let drawings = 0;
  const drawing = (room: number): string =>
    picture((drawings += 1), {
      wrap: one('square', 'square', 'topAndBottom', 'none'),
      from: one('paragraph', 'paragraph', 'line'),
      x: random(6) * 10,
      y: random(5) * 6,
      width: 20 + random(Math.floor(room / 10)) * 10,
      height: 15 + random(6) * 10,
    });
  const table = (): string => {
    const cell = (): string =>
      `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/></w:tcPr>${paragraph((pictures === 'cells' && share(30) ? drawing(60) : '') + words(1 + random(4)))}</w:tc>`;
    const row = (): string => `<w:tr>${cell()}${cell()}</w:tr>`;
    return `<w:tbl><w:tblPr><w:tblW w:w="5200" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/></w:tblGrid>${row()}${row()}</w:tbl>`;
  };

  const blocks: string[] = [];
  const count = 5 + random(9);
  for (let at = 0; at < count; at += 1) {
    if (!noFrames && share(25)) blocks.push(caps && share(50) ? cap() : frame());
    const ends = !!sections && at + 1 < count && share(15);
    const properties = [
      share(12) ? '<w:keepNext/>' : '',
      share(12) ? '<w:keepLines/>' : '',
      share(20) ? '<w:widowControl w:val="0"/>' : '',
      border(),
      spacing(),
      ends ? `<w:sectPr><w:type w:val="${one('continuous', 'nextPage')}"/>${PAGE}</w:sectPr>` : '',
    ].join('');
    if (tables && !ends && share(20)) blocks.push(table());
    else
      blocks.push(
        paragraph((pictures && share(30) ? drawing(120) : '') + words(1 + random(16)), properties)
      );
  }
  blocks.push(paragraph(words(2)));
  return blocks.join('');
}
