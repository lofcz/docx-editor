import { expect, test } from 'bun:test';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import {
  readOoxmlPart,
  serializeOoxmlPart,
  type OoxmlElement,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { createLayoutSession } from '../layout-session.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { readTableStructure } from '../semantic-table.ts';
import { lay, load, styleCascade } from './table-row-keep-fixtures.ts';

// Typing that changes the column widths of a table with rules of every kind.

// Page body: 310pt wide, 170pt tall, twelve 14pt lines.
const p = (text: string, pPr = '') =>
  '<w:p><w:pPr><w:widowControl w:val="0"/>' +
  `<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>${pPr}</w:pPr>` +
  (text ? `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>` : '') +
  '</w:p>';
const tc = (content: string, tcPr = '') => `<w:tc><w:tcPr>${tcPr}</w:tcPr>${content}</w:tc>`;
const tr = (cells: readonly string[], trPr = '') =>
  `<w:tr>${trPr ? `<w:trPr>${trPr}</w:trPr>` : ''}${cells.join('')}</w:tr>`;
const body = (index: number) => tr([0, 1, 2].map((c) => tc(p(`r${index}c${c}`))));
const borders = (edges: Record<string, string>) =>
  '<w:tblBorders>' +
  Object.entries(edges)
    .map(([edge, value]) => `<w:${edge} ${value}/>`)
    .join('') +
  '</w:tblBorders>';
const THIN = borders(
  Object.fromEntries(
    ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map((edge) => [
      edge,
      'w:val="single" w:sz="4"',
    ])
  )
);
// Compound outer rules, a thick inside rule and a dashed inside rule: every stroke kind.
const MIXED = borders({
  top: 'w:val="double" w:sz="12"',
  left: 'w:val="single" w:sz="4"',
  bottom: 'w:val="thinThickSmallGap" w:sz="48"',
  right: 'w:val="triple" w:sz="6"',
  insideH: 'w:val="single" w:sz="24"',
  insideV: 'w:val="dashed" w:sz="8"',
});
const ZERO_MARGINS =
  '<w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="0" w:type="dxa"/>' +
  '<w:bottom w:w="0" w:type="dxa"/><w:right w:w="0" w:type="dxa"/></w:tblCellMar>';
const autofit = (rows: readonly string[], tblBorders = THIN) =>
  `<w:tbl><w:tblPr><w:tblW w:w="6000" w:type="dxa"/>${tblBorders}${ZERO_MARGINS}</w:tblPr>` +
  `<w:tblGrid>${'<w:gridCol w:w="2000"/>'.repeat(3)}</w:tblGrid>${rows.join('')}</w:tbl>`;

const tableNode = (part: OoxmlPart): OoxmlElement =>
  part.root.children
    .find((node) => node.kind === 'body')!
    .children.find((node) => node.kind === 'table')! as OoxmlElement;
const paragraphAt = (part: OoxmlPart, row: number, cell: number): string =>
  readTableStructure(tableNode(part), 310, 0, styleCascade)!.rows[row]!.cells[cell]!.blocks[0]!.id;
const reparsed = (part: OoxmlPart): OoxmlPart => {
  const result = readOoxmlPart(serializeOoxmlPart(part), {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!result.ok) throw Error(result.reason);
  return result.part;
};
/**
 * Type `text` into `paragraphId` through a retained session. Every layout must equal a cold
 * layout of the reparsed part.
 */
function typeBurst(start: OoxmlPart, paragraphId: string, text: string, offset = 0): void {
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache();
  let part = start;
  lay(part, 15, { session, cache });
  for (const [index, character] of [...text].entries()) {
    const edit = applyTreeOp(part, {
      op: 'insertText',
      paragraphId,
      offset: offset + index,
      text: character,
    });
    if (!edit.ok) throw Error(edit.reason);
    part = edit.part;
    expect(lay(part, 15, { session, cache }).pages).toEqual(lay(reparsed(part)).pages);
  }
}

test('thin rules', () => {
  const part = load(autofit(Array.from({ length: 30 }, (_, i) => body(i))));
  typeBurst(part, paragraphAt(part, 13, 1), 'wider ');
});

test('compound, thick and dashed rules with each page keeping its own bottom edge', () => {
  const part = load(
    autofit(
      Array.from({ length: 30 }, (_, i) => body(i)),
      MIXED
    )
  );
  // A page's last row publishes its own bottom rule. A row whose rule does not fit moves to
  // the next page.
  typeBurst(part, paragraphAt(part, 16, 0), 'bottom ');
});

test('mixed cell rules override the table rules on some rows', () => {
  const cellRules =
    '<w:tcBorders><w:top w:val="double" w:sz="4"/><w:bottom w:val="thickThinMediumGap" w:sz="36"/>' +
    '</w:tcBorders>';
  const rows = Array.from({ length: 30 }, (_, i) =>
    i % 4 === 1 ? tr([tc(p(`m${i}a`), cellRules), tc(p(`m${i}b`)), tc(p(`m${i}c`))]) : body(i)
  );
  const part = load(autofit(rows, MIXED));
  typeBurst(part, paragraphAt(part, 12, 2), 'mixed ');
});

test('repeated header rows', () => {
  const header = tr([tc(p('Head A')), tc(p('Head B')), tc(p('Head C'))], '<w:tblHeader/>');
  const part = load(autofit([header, ...Array.from({ length: 40 }, (_, i) => body(i))], MIXED));
  typeBurst(part, paragraphAt(part, 20, 2), 'header ');
});

test('centered, right, justified and empty hidden-mark cells', () => {
  const rows = Array.from({ length: 30 }, (_, i) =>
    tr([
      tc(p(`c${i} mid`, '<w:jc w:val="center"/>')),
      tc(p(`r${i} end`, '<w:jc w:val="right"/>')),
      i % 3 === 0 ? tc(p(''), '<w:hideMark/>') : tc(p(`j${i} both sides`, '<w:jc w:val="both"/>')),
    ])
  );
  const part = load(autofit(rows));
  typeBurst(part, paragraphAt(part, 10, 1), 'aligned ');
});

test('a width change that wraps a row', () => {
  const rows = Array.from({ length: 30 }, (_, i) =>
    i === 4
      ? tr([tc(p('alpha beta gamma delta')), tc(p('x')), tc(p('y'))])
      : tr([tc(p(`r${i}`)), tc(p(`s${i}`)), tc(p(`t${i}`))])
  );
  const part = load(autofit(rows));
  typeBurst(part, paragraphAt(part, 10, 2), 'Supercalifragilistic', 2);
});
