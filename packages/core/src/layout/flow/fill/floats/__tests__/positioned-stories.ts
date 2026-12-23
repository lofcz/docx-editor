// Random documents with positioned tables (`w:tblpPr`), for the layout entry.

import { randomFrom } from '../../../__tests__/toy-story.ts';

export interface Wanted {
  /** What the tables measure their height from. */
  readonly from: 'text' | 'page' | 'both';
  /** Tables with more rows than a page holds, or than are left on it. */
  readonly tall?: boolean;
  /** Tables above their anchor. */
  readonly raised?: boolean;
  /** Tables right behind each other, at one place or at others. */
  readonly pairs?: boolean;
  /** Tables of the run between the text. */
  readonly tables?: boolean;
}

const words = (count: number): string =>
  `<w:r><w:t xml:space="preserve">${'words of text '.repeat(count)}</w:t></w:r>`;
const paragraph = (content: string, properties = ''): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;

export function randomBody(seed: number, { from, tall, raised, pairs, tables }: Wanted): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const one = <T>(...of: readonly T[]): T => of[random(of.length)]!;
  const spacing = (): string =>
    `<w:spacing w:before="${random(3) * 60}" w:after="${random(4) * 60}"/>`;
  const table = (position: string, rows: number, columns: number, width: number): string => {
    const cell = (): string =>
      `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph(words(1 + random(3)))}</w:tc>`;
    const row = (at: number): string =>
      `<w:tr><w:trPr>${at === 0 && share(20) ? '<w:tblHeader/>' : ''}${share(15) ? '<w:cantSplit/>' : ''}</w:trPr>${Array.from({ length: columns }, cell).join('')}</w:tr>`;
    const borders = share(50)
      ? '<w:tblBorders><w:top w:val="single" w:sz="8"/><w:left w:val="single" w:sz="8"/><w:bottom w:val="single" w:sz="8"/><w:right w:val="single" w:sz="8"/><w:insideH w:val="single" w:sz="4"/></w:tblBorders>'
      : '';
    return (
      `<w:tbl><w:tblPr>${position}<w:tblW w:w="${width * columns}" w:type="dxa"/>${borders}<w:tblLayout w:type="fixed"/></w:tblPr>` +
      `<w:tblGrid>${`<w:gridCol w:w="${width}"/>`.repeat(columns)}</w:tblGrid>${Array.from({ length: rows }, (_, at) => row(at)).join('')}</w:tbl>`
    );
  };
  const place = (): string => {
    const vertical =
      from === 'both'
        ? one('text', 'page', 'margin')
        : from === 'page'
          ? one('page', 'margin')
          : 'text';
    const y =
      vertical === 'text'
        ? raised && share(60)
          ? -random(8) * 80
          : random(5) * 60
        : 300 + random(10) * 300;
    return (
      `<w:tblpPr w:leftFromText="${random(3) * 90}" w:rightFromText="${random(3) * 90}" w:topFromText="${raised ? random(2) * 60 : 0}" w:bottomFromText="${random(3) * 40}" w:vertAnchor="${vertical}" w:horzAnchor="${one('text', 'margin', 'page')}" ` +
      (share(30)
        ? `w:tblpXSpec="${one('left', 'center', 'right')}"`
        : `w:tblpX="${1 + random(30) * 100}"`) +
      (vertical !== 'text' && share(25)
        ? ` w:tblpYSpec="${one('top', 'center', 'bottom')}"/>`
        : ` w:tblpY="${y}"/>`) +
      (share(20) ? '<w:tblOverlap w:val="never"/>' : '')
    );
  };
  const positioned = (): string => {
    const at = place();
    const rows = tall ? 1 + random(share(50) ? 24 : 8) : 1 + random(3);
    const columns = 1 + random(2);
    const first = table(at, rows, columns, one(900, 1400, 2700));
    if (!pairs || share(50)) return first;
    return first + table(share(50) ? at : place(), 1 + random(3), 1, one(900, 1400));
  };
  const blocks: string[] = [];
  const count = 5 + random(10);
  for (let at = 0; at < count; at += 1) {
    if (share(30)) blocks.push(positioned());
    if (tables && share(20)) blocks.push(table('', 1 + random(5), 2, 2600));
    const properties = [
      share(12) ? '<w:keepNext/>' : '',
      share(12) ? '<w:keepLines/>' : '',
      share(20) ? '<w:widowControl w:val="0"/>' : '',
      spacing(),
    ].join('');
    blocks.push(paragraph(words(1 + random(18)), properties));
  }
  blocks.push(paragraph(words(2)));
  return blocks.join('');
}
