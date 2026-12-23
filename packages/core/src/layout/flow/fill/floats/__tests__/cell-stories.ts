// Tables whose cells move their pictures after the rows stand: merged and aligned cells, header rows
// that repeat, and rows that a page splits.

import { paragraph, picture, words, type Picture } from './float-stories.ts';

export interface CellStory {
  readonly align: 'top' | 'center' | 'bottom';
  readonly merged: boolean;
  readonly header: boolean;
  readonly wrap: Picture['wrap'];
  /** Lines above the table. */
  readonly above: number;
}

export function cellStory({ align, merged, header, wrap, above }: CellStory): string {
  let pictures = 0;
  const drawing = (): string =>
    picture((pictures += 1), { wrap, from: 'paragraph', x: 10, y: 4, width: 40, height: 30 });
  const cell = (content: string, merge = ''): string =>
    `<w:tc><w:tcPr><w:tcW w:w="2600" w:type="dxa"/>${merge}<w:vAlign w:val="${align}"/></w:tcPr>${content}</w:tc>`;
  const start = merged ? '<w:vMerge w:val="restart"/>' : '';
  const goesOn = merged ? '<w:vMerge/>' : '';
  const row = (left: string, right: string, properties = ''): string =>
    `<w:tr>${properties}${left}${right}</w:tr>`;
  const rows = [
    ...(header
      ? [
          row(
            cell(paragraph(drawing() + words(1))),
            cell(paragraph(words(1))),
            '<w:trPr><w:tblHeader/></w:trPr>'
          ),
        ]
      : []),
    row(cell(paragraph(drawing() + words(2)), start), cell(paragraph(words(9)))),
    row(cell(paragraph(merged ? '' : words(2)), goesOn), cell(paragraph(words(6)))),
    row(cell(paragraph(words(2))), cell(paragraph(words(12)) + paragraph(drawing() + words(3)))),
  ];
  return (
    paragraph(words(1)).repeat(above) +
    '<w:tbl><w:tblPr><w:tblW w:w="5200" w:type="dxa"/></w:tblPr>' +
    '<w:tblGrid><w:gridCol w:w="2600"/><w:gridCol w:w="2600"/></w:tblGrid>' +
    `${rows.join('')}</w:tbl>${paragraph(words(8))}`
  );
}

export const CELL_STORIES: readonly (readonly [string, CellStory])[] = (
  ['top', 'center', 'bottom'] as const
).flatMap((align) =>
  [true, false].flatMap((merged) =>
    [true, false].flatMap((header) =>
      (['square', 'topAndBottom', 'none'] as const).flatMap((wrap) =>
        [0, 4, 8].map((above): readonly [string, CellStory] => [
          `${align} ${merged ? 'merged' : 'alone'} ${header ? 'header' : 'plain'} ${wrap} ${above}`,
          { align, merged, header, wrap, above },
        ])
      )
    )
  )
);
