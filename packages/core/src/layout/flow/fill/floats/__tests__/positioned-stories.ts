// Random documents with positioned tables (`w:tblpPr`), for the layout entry.

import { load } from '../../../../__tests__/anchored-drawing-test-fixtures.ts';
import type { NotesLayoutInput } from '../../../../note-layout-input.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../../../store/package/note-properties.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';
import { picture } from './float-stories.ts';
import { document } from './frame-stories.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';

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
  /** Pictures that the cells anchor. */
  readonly pictures?: boolean;
  /** Footnotes, in the cells and in the text. */
  readonly notes?: boolean;
}

const words = (count: number): string =>
  `<w:r><w:t xml:space="preserve">${'words of text '.repeat(count)}</w:t></w:r>`;
const paragraph = (content: string, properties = ''): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;

/** A document of {@link randomBody} with a footnote for each of its references. */
export function documentWithNotes(body: string, seed: number, compatibilityMode: number) {
  const random = randomFrom(seed + 500);
  const { part, options } = document(body, compatibilityMode);
  const count = body.split('<w:footnoteReference').length - 1;
  const notes = Array.from(
    { length: count },
    (_, at) =>
      `<w:footnote w:id="${at + 1}">${paragraph(words(1 + random(random(5) ? 6 : 50)))}</w:footnote>`
  );
  const footnotesPart = load(`<w:footnotes xmlns:w="${W}">${notes.join('')}</w:footnotes>`);
  const [footnotes, endnotes] = [resolveFootnoteProperties(), resolveEndnoteProperties()];
  const input: NotesLayoutInput = {
    footnotesPart,
    endnotesPart: null,
    documentFootnoteProps: footnotes,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: [footnotes],
    endnotePropsBySection: [endnotes],
    measurer: options.measurer,
    compatibilityMode,
    producer: 'notes',
  };
  return { part, options: { ...options, notes: input } };
}

export function randomBody(
  seed: number,
  { from, tall, raised, pairs, tables, notes, pictures }: Wanted
): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const one = <T>(...of: readonly T[]): T => of[random(of.length)]!;
  let cited = 0;
  const reference = (percent: number): string =>
    notes && share(percent) ? `<w:r><w:footnoteReference w:id="${(cited += 1)}"/></w:r>` : '';
  let drawings = 0;
  const drawing = (): string =>
    pictures && share(20)
      ? picture((drawings += 1), {
          wrap: one('square', 'square', 'topAndBottom', 'none'),
          from: one('paragraph', 'paragraph', 'line'),
          x: random(4) * 10,
          y: random(4) * 6,
          width: 15 + random(3) * 10,
          height: 10 + random(4) * 8,
        })
      : '';
  const spacing = (): string =>
    `<w:spacing w:before="${random(3) * 60}" w:after="${random(4) * 60}"/>`;
  const table = (position: string, rows: number, columns: number, width: number): string => {
    const cell = (): string =>
      `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/></w:tcPr>${paragraph(drawing() + words(1 + random(3)) + reference(12))}</w:tc>`;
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
    blocks.push(paragraph(words(1 + random(18)) + reference(20), properties));
  }
  blocks.push(paragraph(words(2)));
  return blocks.join('');
}
