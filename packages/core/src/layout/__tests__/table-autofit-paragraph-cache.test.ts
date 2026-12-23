// The widths of a paragraph in an autofit table are kept from one layout to the next. Each layout has
// inputs of its own, so the key says what the widths come from: the paragraph and its values.

import { expect, test } from 'bun:test';
import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../store/index.ts';
import { createLayoutSession } from '../layout-session.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { layoutSemanticDocument } from '../semantic-layout.ts';
import {
  autofitContextOf,
  paragraphContentWidthsPt,
  type AutofitView,
} from '../table-autofit-widths.ts';
import type { AutofitFlowDeps } from '../table-autofit-context.ts';
import { readTableStructure } from '../semantic-table.ts';
import { load, row, table, measurer, styleCascade } from './table-row-keep-fixtures.ts';

const VIEW: AutofitView = {
  styleCascade,
  displayMode: 'all-markup',
  authorFilter: undefined,
  readNested: () => null,
};

/** The first paragraph of every row, with a measurer that counts what it is asked. */
function fixture(rows: readonly string[]) {
  const part = load(table(rows));
  const node = part.root.children
    .find((n) => n.kind === 'body')!
    .children.find((n) => n.kind === 'table')! as OoxmlElement;
  const paragraphs = readTableStructure(node, 310, 0, styleCascade)!.rows.map(
    ({ cells }) => cells[0]!.blocks[0]!
  );
  let calls = 0;
  const counting: typeof measurer = {
    ...measurer,
    measure(text, style) {
      calls += 1;
      return measurer.measure(text, style) * (style.bold ? 2 : 1);
    },
  };
  /** Widths in a layout of its own, and whether they were measured. */
  const read = (
    index: number,
    deps: Partial<AutofitFlowDeps> = {},
    view: Partial<AutofitView> = {}
  ) => {
    calls = 0;
    const context = autofitContextOf({
      measurer: counting,
      producer: 'same',
      tocLinkStyleRanges: undefined,
      ...deps,
    });
    const widths = paragraphContentWidthsPt(paragraphs[index]!, {
      context,
      view: { ...VIEW, ...view },
      tableCellStyle: undefined,
    });
    return { widths, measured: calls > 0 };
  };
  return { paragraphs, read };
}

test('paragraph tokens stay local to one immutable flow context', () => {
  const [paragraph] = fixture([row('value')]).paragraphs;
  let reads = 0;
  const first = autofitContextOf({
    measurer,
    tocLinkStyleRanges: undefined,
    projectionTokenForParagraph: () => {
      reads++;
      return 'first';
    },
  });
  const token = first.paragraphToken!(paragraph!);
  expect(first.paragraphToken!(paragraph!)).toBe(token);
  expect(reads).toBe(1);
  const second = autofitContextOf({
    measurer,
    tocLinkStyleRanges: undefined,
    projectionTokenForParagraph: () => 'second',
  });
  expect(second.paragraphToken!(paragraph!)).not.toBe(token);
});

test('the next layout keeps the widths of a paragraph', () => {
  const { read } = fixture([row('value')]);
  const first = read(0);
  expect(first.measured).toBe(true);
  expect(read(0)).toEqual({ widths: first.widths, measured: false });
});

test('other fonts and another view of the revisions measure it again', () => {
  const { read } = fixture([row('value')]);
  read(0);
  expect(read(0, { producer: 'other-fonts' }).measured).toBe(true);
  expect(read(0, {}, { displayMode: 'original' }).measured).toBe(true);
});

test('another value of the paragraph measures it again', () => {
  const { read } = fixture([row('value')]);
  const value = (token: string) => ({ projectionTokenForParagraph: () => token });
  read(0, value('one'));
  expect(read(0, value('one')).measured).toBe(false);
  expect(read(0, value('two')).measured).toBe(true);
});

test('the token of a paragraph names its own values, and none from elsewhere', () => {
  const { paragraphs } = fixture([row('value')]);
  const tokenWith = (deps: Partial<AutofitFlowDeps>): string =>
    autofitContextOf({ measurer, tocLinkStyleRanges: undefined, ...deps }).paragraphToken!(
      paragraphs[0]!
    );
  const { id } = paragraphs[0]!;
  const refs = (own: string, story: string) =>
    ({ valuesToken: story, tokenForParagraph: (at: string) => (at === id ? own : '') }) as never;
  const item = (cacheToken: string) => ({ cacheToken }) as never;
  const ranges = (at: string) => new Map([[at, [{ start: 0, end: 1 }]]]) as never;
  for (const [elsewhere, own] of [
    [{ listItems: new Map([['x', item('a')]]) }, { listItems: new Map([[id, item('a')]]) }],
    [{ refFields: refs('', 'story 2') }, { refFields: refs('page 7', 'story 3') }],
    [{ projectionTokenForParagraph: () => '' }, { projectionTokenForParagraph: () => 'value' }],
    [{ fieldCodeRanges: ranges('x') }, { fieldCodeRanges: ranges(id) }],
    [{ tocLinkStyleRanges: ranges('x') }, { tocLinkStyleRanges: ranges(id) }],
  ] as readonly (readonly [Partial<AutofitFlowDeps>, Partial<AutofitFlowDeps>])[]) {
    expect(tokenWith(elsewhere)).toBe(tokenWith({}));
    expect(tokenWith(own)).not.toBe(tokenWith({}));
  }
});

test('paragraphs share widths only for identical plain text, properties and values', () => {
  const run = '<w:r><w:t>same</w:t></w:r>';
  const content = [
    run,
    '<w:bookmarkStart w:id="7" w:name="Here"/>' + run + '<w:bookmarkEnd w:id="7"/>',
    run,
    run.replace('<w:r>', '<w:r><w:rPr><w:b/></w:rPr>'),
    run.replace('<w:t>same</w:t>', '<w:t>sa</w:t><w:t>me</w:t>'),
    run,
    '<w:hyperlink w:anchor="Here">' + run + '</w:hyperlink>',
    run,
    run,
  ];
  const { paragraphs, read } = fixture(
    content.map((entry, at) => row(String(at), { first: '<w:p>' + entry + '</w:p>' }))
  );
  const { widths, measured } = read(0);
  expect(measured).toBe(true);
  expect(read(1)).toEqual({ widths, measured: false });
  expect(read(7)).toEqual({ widths, measured: false });
  expect(read(8, { producer: 'new-fonts' })).toEqual({ widths, measured: true });
  const projectionTokenForParagraph = (paragraph: OoxmlElement) =>
    paragraph === paragraphs[2] ? 'different' : '';
  expect(read(2, { projectionTokenForParagraph })).toEqual({ widths, measured: true });
  const bold = read(3);
  expect(bold.measured).toBe(true);
  expect(bold.widths.max).toBeGreaterThan(widths.max);
  for (const index of [4, 6]) expect(read(index)).toEqual({ widths, measured: true });
  expect(read(5, {}, { displayMode: 'original' })).toEqual({ widths, measured: true });
});

test('a letter in a cell measures its paragraph and none of the other cells', () => {
  const rows = Array.from({ length: 120 }, (_, at) => row(`Row${at}`));
  const autofit = table(rows).replace('<w:tblLayout w:type="fixed"/>', '');
  const part = load(autofit);
  const measured: string[] = [];
  const watching: typeof measurer = {
    ...measurer,
    measure(text, style) {
      measured.push(text);
      return measurer.measure(text, style);
    },
  };
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache<never>();
  const options = { measurer: watching, styleCascade, session, cache, producer: 'same' };
  layoutSemanticDocument(part, 1, options);
  expect(measured.some((text) => text.includes('Row90'))).toBe(true);
  measured.length = 0;
  const node = part.root.children
    .find((n) => n.kind === 'body')!
    .children.find((n) => n.kind === 'table')! as OoxmlElement;
  const { id } = readTableStructure(node, 310, 0, styleCascade)!.rows[7]!.cells[0]!.blocks[0]!;
  const edit = applyTreeOp(part, { op: 'insertText', paragraphId: id, offset: 0, text: 'x' });
  if (!edit.ok) throw new Error(edit.reason);
  layoutSemanticDocument(edit.part, 2, options);
  expect(measured.length).toBeGreaterThan(0);
  expect(measured.filter((text) => text.includes('Row') && !text.includes('Row7'))).toEqual([]);
});
