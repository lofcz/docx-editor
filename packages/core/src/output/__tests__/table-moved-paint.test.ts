import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();
import { describe, expect, test } from 'bun:test';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { createParagraphLayoutCache } from '../../layout/layout-cache.ts';
import { createLayoutSession } from '../../layout/layout-session.ts';
import type { BlockFragmentRecord, TableRowFragmentRecord } from '../../layout/semantic-records.ts';
import { sameRowContent } from '../../layout/table-row-content.ts';
import { lay, load, para } from '../../layout/__tests__/table-row-keep-fixtures.ts';
import { applyTreeOp } from '../../store/store/tree-ops.ts';
import { paintSemanticLayout } from '../semantic-paint.ts';

// A body holds 170pt. A row is 14pt high, so twelve rows fill a page.

const EXACT = '<w:spacing w:before="0" w:after="0" w:line="280" w:lineRule="exact"/>';
/** A ruled paragraph: paint makes one anew when it has to find out what changed. */
const RULED = '<w:pBdr><w:left w:val="single" w:sz="4" w:space="1" w:color="FF0000"/></w:pBdr>';

const cell = (text: string, { pPr = RULED, tcPr = '' } = {}) =>
  `<w:tc><w:tcPr><w:tcW w:w="0" w:type="auto"/>${tcPr}</w:tcPr>` +
  `<w:p><w:pPr>${pPr}${EXACT}</w:pPr><w:r><w:t>${text}</w:t></w:r></w:p></w:tc>`;

const grid = (rows: readonly string[]) =>
  '<w:tbl><w:tblPr><w:tblW w:w="0" w:type="auto"/></w:tblPr>' +
  '<w:tblGrid><w:gridCol w:w="1200"/><w:gridCol w:w="1200"/></w:tblGrid>' +
  `${rows.map((cells) => `<w:tr>${cells}</w:tr>`).join('')}</w:tbl>`;

const rows = (count: number) =>
  Array.from({ length: count }, (_, at) => cell(`Left${at}`) + cell(`Right${at}`));

const idOf = (block: BlockFragmentRecord): string =>
  block.kind === 'paragraph' ? block.paragraphId : block.tableId;

/** The elements that a step made, also those that it threw away. */
function madeBy(step: () => void): HTMLElement[] {
  const make = document.createElement.bind(document);
  const made: HTMLElement[] = [];
  document.createElement = ((name: string) => {
    const element = make(name);
    made.push(element);
    return element;
  }) as typeof document.createElement;
  try {
    step();
  } finally {
    document.createElement = make;
  }
  return made;
}

type Edit = Parameters<typeof applyTreeOp>[1];

function open(body: string) {
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache();
  const container = document.createElement('div');
  /** `made`: how many elements the last paint made for paragraphs in cells. */
  const state = { container, part: load(body), layout: lay(load(body)), made: 0, draw, apply };
  function draw(part: OoxmlPart): void {
    state.part = part;
    state.layout = lay(part, 15, { session, cache });
    const inCells = new Set(
      rowRecords(state).flatMap(({ cells }) => cells.flatMap(({ blocks }) => blocks.map(idOf)))
    );
    state.made = madeBy(() => paintSemanticLayout(container, state.layout, { scale: 1 })).filter(
      ({ dataset }) => dataset.paragraphId && !dataset.start && inCells.has(dataset.paragraphId)
    ).length;
    const cold = document.createElement('div');
    paintSemanticLayout(cold, lay(part), { scale: 1 });
    expect(container.innerHTML).toBe(cold.innerHTML);
  }
  function apply(op: Edit): void {
    const edit = applyTreeOp(state.part, op);
    if (!edit.ok) throw new Error(edit.reason);
    draw(edit.part);
  }
  draw(state.part);
  return state;
}
type Session = ReturnType<typeof open>;

const childrenOf = (node: OoxmlNode, kind: string): OoxmlElement[] =>
  'children' in node ? (node.children as OoxmlElement[]).filter((it) => it.kind === kind) : [];
const bodyOf = ({ part }: Session): OoxmlElement => childrenOf(part.root, 'body')[0]!;
const paragraphInCell = (state: Session, row: number, column: number): string => {
  const at = childrenOf(childrenOf(bodyOf(state), 'table')[0]!, 'tableRow')[row]!;
  return childrenOf(childrenOf(at, 'tableCell')[column]!, 'paragraph')[0]!.id;
};

const all = (root: ParentNode, selector: string): HTMLElement[] =>
  Array.from(root.querySelectorAll<HTMLElement>(selector));
const pageOf = (element: Element): string | undefined =>
  element.closest<HTMLElement>('.docx-page')?.dataset.pageIndex;
const rowRecords = ({ layout }: Pick<Session, 'layout'>): TableRowFragmentRecord[] =>
  layout.pages.flatMap(({ fragments }) =>
    fragments.flatMap((block) => (block.kind === 'table' ? block.rows : []))
  );

/** Whether both are the same elements, not only equal ones. */
const areThe = (found: readonly Element[], known: readonly Element[]): boolean =>
  found.length === known.length && found.every((element, at) => element === known[at]);

/** The elements inside `root` that a step wrote to. */
function written(root: HTMLElement, step: () => void): Set<Node> {
  const observer = new MutationObserver(() => {});
  observer.observe(root, {
    subtree: true,
    childList: true,
    characterData: true,
    attributes: true,
  });
  step();
  const targets = new Set(observer.takeRecords().map(({ target }) => target));
  observer.disconnect();
  return targets;
}

describe('a table that only moved', () => {
  test('goes to the next page and back with its elements, whatever its cells hold', () => {
    const state = open(para('Before', 3) + grid(rows(5)) + para('After'));
    const before = state.part;
    const [table] = all(state.container, '.docx-table-fragment');
    const inside = all(table!, '*');
    const breakPage = (): void =>
      state.apply({
        op: 'insertPageBreak',
        paragraphId: childrenOf(bodyOf(state), 'paragraph')[0]!.id,
        // Two of the three lines go along, so the table stands higher on its new page.
        offset: 10,
      });
    for (const [step, page] of [
      [breakPage, '1'],
      [() => state.draw(before), '0'],
    ] as const) {
      const { top } = table!.style;
      const targets = written(table!, step);
      expect(table!.style.top).not.toBe(top);
      expect(areThe(all(state.container, '.docx-table-fragment'), [table!])).toBe(true);
      expect(pageOf(table!)).toBe(page);
      expect(areThe(all(table!, '*'), inside)).toBe(true);
      targets.delete(table!);
      expect(targets.size).toBe(0);
      expect(state.made).toBe(0);
    }
  });

  test('moves down its page by its own place alone', () => {
    const state = open(para('Before', 1) + grid(rows(5)) + para('After'));
    const [table] = all(state.container, '.docx-table-fragment');
    const { top } = table!.style;
    const [first] = childrenOf(bodyOf(state), 'paragraph');
    const targets = written(table!, () =>
      state.apply({ op: 'splitParagraph', paragraphId: first!.id, offset: 3 })
    );
    expect(table!.style.top).not.toBe(top);
    expect(targets.size).toBe(1);
    expect(targets.has(table!)).toBe(true);
    expect(state.made).toBe(0);
  });
});

describe('a row that only moved', () => {
  test('keeps its cells on its page and over a page break, and comes back with them', () => {
    const state = open(grid(rows(40)));
    const before = state.part;
    const table = childrenOf(bodyOf(state), 'table')[0]!;
    const third = childrenOf(table, 'tableRow')[2]!;
    const painted = () =>
      new Map(all(state.container, '.docx-table-row').map((row) => [row.dataset.rowId!, row]));
    const inside = new Map([...painted()].map(([id, row]) => [id, all(row, '*')]));
    const steps: (() => void)[] = [
      () =>
        state.apply({ op: 'insertTableRow', tableId: table.id, rowId: third.id, where: 'below' }),
      () => state.draw(before),
    ];
    for (const step of steps) {
      const pages = new Map([...painted()].map(([id, row]) => [id, pageOf(row)]));
      step();
      let crossed = 0;
      for (const [id, row] of painted()) {
        const known = inside.get(id);
        if (!known) continue;
        expect(areThe(all(row, '*'), known)).toBe(true);
        if (pages.get(id) !== pageOf(row)) crossed += 1;
      }
      expect(crossed).toBeGreaterThan(2);
      // Only a row that opens or closes a page, before or now, is compared.
      expect(state.made).toBeLessThanOrEqual(4 * 2 * state.layout.pages.length);
    }
  });

  test('takes a letter in place after it moved', () => {
    const state = open(para('Before', 1) + grid(rows(5)) + para('After'));
    const [first] = childrenOf(bodyOf(state), 'paragraph');
    state.apply({ op: 'splitParagraph', paragraphId: first!.id, offset: 3 });
    const kept = all(state.container, '.docx-table-row');
    const paragraphId = paragraphInCell(state, 1, 0);
    state.apply({ op: 'insertText', paragraphId, offset: 1, text: 'x' });
    expect(areThe(all(state.container, '.docx-table-row'), kept)).toBe(true);
    state.apply({ op: 'splitParagraph', paragraphId: first!.id, offset: 1 });
    expect(areThe(all(state.container, '.docx-table-row'), kept)).toBe(true);
  });
});

test('a cell that moved with its column writes new words in the color their band asks for', () => {
  const shade = (fill: string): string => `<w:shd w:val="clear" w:color="auto" w:fill="${fill}"/>`;
  // Black text on the white band, in a cell whose own text is white.
  const dark = { pPr: shade('FFFFFF'), tcPr: shade('000000') };
  const state = open(
    grid([
      cell('Wide', { pPr: '' }) + cell('The longest text', { pPr: '' }),
      cell('A', { pPr: '' }) + cell('Dark', dark),
    ])
  );
  const type = (row: number, column: number, offset: number, text: string): void =>
    state.apply({
      op: 'insertText',
      paragraphId: paragraphInCell(state, row, column),
      offset,
      text,
    });
  type(0, 0, 0, 'Wider than before ');
  const kept = all(state.container, '.docx-table-cell')[3]!;
  // A space at the end of a line is a run of its own, so the paragraph gets new runs.
  type(1, 1, 4, ' ');
  type(1, 1, 5, 'x');
  type(1, 1, 6, ' and a text for two lines');
  expect(all(state.container, '.docx-table-cell')[3]).toBe(kept);
});

test('layout knows a row at another place, and a row with other rules is another one', () => {
  const state = open(para('Before', 1) + grid(rows(20)) + para('After'));
  const old = rowRecords(state);
  const [first] = childrenOf(bodyOf(state), 'paragraph');
  state.apply({ op: 'splitParagraph', paragraphId: first!.id, offset: 3 });
  const now = rowRecords(state);
  expect(now.map(({ id }) => id)).toEqual(old.map(({ id }) => id));
  const same = now.map((row, at) => sameRowContent(old[at]!, row));
  // The row that ends the page and the one that opens the next are others than before.
  expect(same.filter((it) => !it).length).toBeLessThanOrEqual(4);
  expect(old.some((row, at) => row !== now[at] && same[at])).toBe(true);
  for (const [at, row] of now.entries()) {
    const { borders } = row.cells[0]!;
    if (same[at]) expect(borders?.strokes).toEqual(old[at]!.cells[0]!.borders?.strokes);
    expect(sameRowContent(row, now[(at + 1) % now.length]!)).toBe(false);
  }
});
