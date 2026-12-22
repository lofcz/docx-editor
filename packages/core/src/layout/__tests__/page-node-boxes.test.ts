import { afterEach, describe, expect, test } from 'bun:test';
import { mountAnchorEditor } from '../../editor/__tests__/scroll-to-anchor-fixture.ts';
import { docx } from '../../editor/__tests__/paginated-surface-fixtures.ts';
import type { OoxmlNode } from '../../store/ooxml/types.ts';
import { pageNodeBoxes } from '../page-node-boxes.ts';

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

const p = (text: string, properties = '') =>
  `<w:p>${properties}<w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;
const cell = (text: string, properties = '') =>
  `<w:tc><w:tcPr>${properties}</w:tcPr>${p(text)}</w:tc>`;
const TABLE =
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="3000"/></w:tblGrid>' +
  `<w:tr>${cell('wide', '<w:gridSpan w:val="2"/>')}</w:tr>` +
  `<w:tr>${cell('left')}${cell('right')}</w:tr></w:tbl>`;

function open(body: string) {
  const { editor, destroy } = mountAnchorEditor(docx(body));
  cleanups.push(destroy);
  const surface = editor.surface!;
  const ids = (localName: string) => {
    const found: string[] = [];
    const visit = (node: OoxmlNode): void => {
      if (node.kind === 'textValue') return;
      if (node.localName === localName) found.push(node.id);
      node.children.forEach(visit);
    };
    visit(surface.session.part().root);
    return found;
  };
  return { page: surface.publishedLayout().pages[0]!, ids };
}

describe('pageNodeBoxes', () => {
  test('answers for tables, rows and cells, merged cells included', () => {
    const { page, ids } = open(p('before') + TABLE + p('after'));
    const [table] = ids('tbl');
    const rows = ids('tr');
    const cells = ids('tc');
    const boxes = pageNodeBoxes(page, new Set([table!, ...rows, ...cells]));
    const of = (id: string) => boxes.filter((box) => box.nodeId === id);
    expect(of(table!).map((box) => box.kind)).toEqual(['table']);
    expect(rows.map((id) => of(id)[0]!.kind)).toEqual(['row', 'row']);
    const [wide, left, right] = cells.map((id) => of(id)[0]!.box);
    expect(wide!.width).toBeCloseTo(left!.width + right!.width, 1);
    expect(right!.x).toBeCloseTo(left!.x + left!.width, 1);
    expect(left!.y).toBeCloseTo(wide!.y + wide!.height, 1);
  });

  test('separates the lines of a paragraph from the spacing around them', () => {
    const { page, ids } = open(
      p('before') +
        p('spaced', '<w:pPr><w:spacing w:before="480" w:after="480"/></w:pPr>') +
        p('after')
    );
    const spaced = ids('p')[1]!;
    const [found] = pageNodeBoxes(page, new Set([spaced]));
    expect(found!.kind).toBe('paragraph');
    expect(found!.lines!.height).toBeGreaterThan(0);
    expect(found!.lines!.height).toBeLessThan(40);
    expect(found!.lines!.y).toBeGreaterThanOrEqual(found!.box.y);
  });

  test('answers nothing for nodes that nobody asked about', () => {
    const { page } = open(p('before') + TABLE);
    expect(pageNodeBoxes(page, new Set())).toEqual([]);
    expect(pageNodeBoxes(page, new Set(['missing']))).toEqual([]);
  });
});
