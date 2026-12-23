// Random stories with tables, laid out by the page filler.

import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../index.ts';
import type { BlockFragmentRecord, TableFragmentRecord } from '../../../semantic-records.ts';
import { randomFrom } from '../../__tests__/toy-story.ts';
import type { FlowBlock } from '../../page-filler.ts';
import { fillStory, flowBlocks } from './box-source.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 260,
  height: 220,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const measurer = createFixedMeasurer(6, 14);

export interface Mix {
  readonly keeps?: boolean;
  readonly heights?: boolean;
  readonly breaks?: boolean;
  readonly nested?: boolean;
  readonly spacing?: boolean;
  readonly merges?: boolean;
}

export function story(seed: number, mix: Mix): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const words = (count: number) => 'words of text '.repeat(count);
  const paragraph = (count: number, keeps = false) =>
    '<w:p><w:pPr>' +
    (keeps && share(25) ? '<w:keepNext/>' : '') +
    (keeps && share(10) ? '<w:keepLines/>' : '') +
    (mix.breaks && share(4) ? '<w:pageBreakBefore/>' : '') +
    (share(15) ? '<w:widowControl w:val="0"/>' : '') +
    `<w:spacing w:before="${random(3) * 60}" w:after="${random(3) * 80}"/></w:pPr>` +
    `<w:r><w:t xml:space="preserve">${words(count)}</w:t></w:r></w:p>`;
  const edge = (name: string) =>
    share(70) ? `<w:${name} w:val="single" w:sz="${4 + random(3) * 8}" w:space="0"/>` : '';
  const table = (depth: number): string => {
    const columns = 1 + random(3);
    const width = Math.floor((depth ? 2400 : 4600) / columns);
    const headers = share(50) ? 1 + random(2) : 0;
    const open = new Array<number>(columns).fill(0);
    const row = (at: number): string => {
      const properties =
        (at < headers ? '<w:tblHeader/>' : '') +
        (mix.keeps && share(15) ? '<w:cantSplit/>' : '') +
        (mix.heights && share(25)
          ? `<w:trHeight w:val="${200 + random(6) * 300}" w:hRule="${share(30) ? 'exact' : 'atLeast'}"/>`
          : '');
      const cells = Array.from({ length: columns }, (_, column) => {
        let merge = '';
        if (mix.merges && open[column]! > 0) {
          open[column]! -= 1;
          merge = '<w:vMerge/>';
        } else if (mix.merges && share(15)) {
          open[column] = 1 + random(3);
          merge = '<w:vMerge w:val="restart"/>';
        }
        const content = Array.from({ length: 1 + random(share(20) ? 4 : 2) }, () =>
          paragraph(random(share(20) ? 24 : 5), mix.keeps)
        ).join('');
        const inner = mix.nested && depth === 0 && share(8) ? table(1) + '<w:p/>' : '';
        return `<w:tc><w:tcPr><w:tcW w:w="${width}" w:type="dxa"/>${merge}</w:tcPr>${merge === '<w:vMerge/>' ? '<w:p/>' : content + inner}</w:tc>`;
      }).join('');
      return `<w:tr><w:trPr>${properties}</w:trPr>${cells}</w:tr>`;
    };
    const borders = ['top', 'left', 'bottom', 'right', 'insideH', 'insideV'].map(edge).join('');
    const spacing = mix.spacing && share(50) ? '<w:tblCellSpacing w:w="40" w:type="dxa"/>' : '';
    return (
      `<w:tbl><w:tblPr><w:tblW w:w="${width * columns}" w:type="dxa"/>${spacing}` +
      `<w:tblBorders>${borders}</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid>` +
      `<w:gridCol w:w="${width}"/>`.repeat(columns) +
      `</w:tblGrid>${Array.from({ length: 1 + random(depth ? 4 : 9) }, (_, at) => row(at)).join('')}</w:tbl>`
    );
  };
  return Array.from({ length: 3 + random(6) }, () =>
    share(50) ? table(0) : paragraph(random(20), mix.keeps)
  )
    .concat('<w:p/>')
    .join('');
}

/** Records without the names that count parts and lines, with rounded numbers. */
export function plain(value: unknown, key = ''): unknown {
  if (key === 'id' || key === 'fragmentIndex') return undefined;
  if (typeof value === 'number') return Math.round(value * 1000) / 1000;
  if (Array.isArray(value)) return value.map((item) => plain(item));
  if (value && typeof value === 'object')
    return Object.fromEntries(
      Object.entries(value)
        .map(([name, item]) => [name, plain(item, name)] as const)
        .filter(([, item]) => item !== undefined)
    );
  return value;
}

/** The first place where two layouts differ, or null. */
export function difference(left: unknown, right: unknown, path = 'pages'): string | null {
  if (Object.is(left, right)) return null;
  if (!left || !right || typeof left !== 'object' || typeof right !== 'object')
    return `${path}: ${JSON.stringify(left)?.slice(0, 200)}, filled ${JSON.stringify(right)?.slice(0, 200)}`;
  const [mine, other] = [left as Record<string, unknown>, right as Record<string, unknown>];
  for (const key of new Set([...Object.keys(mine), ...Object.keys(other)])) {
    const found = difference(mine[key], other[key], `${path}.${key}`);
    if (found) return found;
  }
  return null;
}

const linesOf = (blocks: readonly BlockFragmentRecord[]): readonly unknown[] =>
  blocks.map((block) =>
    block.kind === 'table'
      ? shownTable(block)
      : [block.paragraphId.split('#')[1], block.range.start, block.range.end, block.box.y]
  );

/** The rows of a table on a page: which, how they go on, how high, and what their cells hold. */
const shownTable = ({ rows, box }: TableFragmentRecord): unknown => ({
  y: box.y,
  rows: rows.map((row) => [
    `${row.isHeaderRepeat ? 'repeat ' : ''}${row.isContinuation ? '>' : ''}${row.rowIndex}${row.hasContinuation ? '>' : ''}`,
    row.box.height,
    ...row.cells.map((cell) => [cell.box.height, linesOf(cell.blocks)]),
  ]),
});

export function laidOut(body: string, compatibilityMode: number) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const session = createLayoutSession();
  layoutSemanticDocument(read.part, 1, {
    measurer,
    geometry,
    session,
    compatibilityMode,
  });
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks = flowBlocks(session, rules);
  const pages = fillStory(blocks, rules, geometry);
  const alone = (): readonly FlowBlock[] => flowBlocks(session, rules);
  return {
    pages: plain(pages),
    /** What stands on each page and where, small enough to store. */
    shown: pages.map(({ content }) =>
      content.placed.map(({ block, from, to, y, rows }) =>
        rows ? shownTable(rows) : [block.split('#')[1], from.offset, to?.offset ?? 'end', y]
      )
    ),
    /** The same pages, each filled as the only one. */
    alone: () => plain(fillStory(blocks, rules, geometry, alone)),
  };
}
