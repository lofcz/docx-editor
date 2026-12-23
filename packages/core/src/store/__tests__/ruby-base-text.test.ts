// Text with a phonetic guide (`w:ruby`, ECMA-376 Part 1, 17.3.3.25): its base is text of the line.

import { expect, test } from 'bun:test';
import { serializeOoxmlPart } from '../package/ooxml-serialize.ts';
import {
  readOoxmlPart,
  type OoxmlNode,
  type OoxmlParagraphNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';
import { validateOoxmlPart } from '../package/ooxml-validate.ts';
import { applyTreeOp, paragraphTextOf, type TreeDocOp } from '../store/tree-ops.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const run = (text: string, properties = '') =>
  `<w:r>${properties && `<w:rPr>${properties}</w:rPr>`}<w:t${text.trim() === text ? '' : ' xml:space="preserve"'}>${text}</w:t></w:r>`;
const RUBY_PR =
  '<w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="12"/><w:hpsRaise w:val="22"/><w:hpsBaseText w:val="24"/><w:lid w:val="ja-JP"/></w:rubyPr>';
const ruby = (base: string, guide: string) =>
  `<w:ruby>${RUBY_PR}<w:rt>${run(guide, '<w:sz w:val="12"/>')}</w:rt><w:rubyBase>${base}</w:rubyBase></w:ruby>`;
const guided = (base: string, guide: string) => `<w:r>${ruby(run(base), guide)}</w:r>`;

function load(content: string): OoxmlPart {
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body><w:p>${content}</w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

function paragraphs(node: OoxmlNode): OoxmlParagraphNode[] {
  if (node.kind === 'textValue') return [];
  return node.kind === 'paragraph' ? [node] : node.children.flatMap(paragraphs);
}
const texts = (part: OoxmlPart) => paragraphs(part.root).map(({ id }) => paragraphTextOf(part, id));

type Step = TreeDocOp extends infer Op
  ? Op extends { paragraphId: string }
    ? Omit<Op, 'paragraphId'>
    : never
  : never;
function edit(part: OoxmlPart, ...steps: Step[]): { part: OoxmlPart; xml: string } {
  for (const step of steps) {
    const paragraphId = paragraphs(part.root)[0]!.id;
    const result = applyTreeOp(part, { ...step, paragraphId } as TreeDocOp);
    if (!result.ok) throw new Error(`${result.reason}: ${result.detail ?? ''}`);
    ({ part } = result);
  }
  expect(validateOoxmlPart(part)).toEqual({ ok: true });
  return { part, xml: serializeOoxmlPart(part) };
}

const SENTENCE = run('In ') + guided('東京', 'とうきょう') + run(' now');

test('the base is text of the paragraph, the guide is not, and a save keeps both', () => {
  const part = load(SENTENCE);
  expect(texts(part)).toEqual(['In 東京 now']);
  expect(edit(part).xml).toContain(SENTENCE);
});

test('typing inside the base stays there, and at its edges it does not', () => {
  const type = (offset: number) =>
    edit(load(SENTENCE), { op: 'insertText', offset, text: 'X' } as Step);
  expect(type(4).xml).toContain('<w:rubyBase>' + run('東X京') + '</w:rubyBase>');
  for (const [offset, text] of [
    [3, 'In X東京 now'],
    [5, 'In 東京X now'],
  ] as const) {
    const { part, xml } = type(offset);
    expect(texts(part)).toEqual([text]);
    expect(xml).toContain('<w:rubyBase>' + run('東京') + '</w:rubyBase>');
  }
});

test('the guide stays while a letter of its base does', () => {
  const remove = (start: number, end: number) =>
    edit(load(SENTENCE), { op: 'deleteText', start, end } as Step);
  expect(remove(3, 4).xml).toContain('とうきょう');
  expect(remove(3, 5).xml).not.toContain('ruby');
  expect(texts(remove(2, 6).part)).toEqual(['Innow']);
});

test('a paragraph divided inside the base keeps the guide over both parts', () => {
  const { part, xml } = edit(load(SENTENCE), { op: 'splitParagraph', offset: 4 } as Step);
  expect(texts(part)).toEqual(['In 東', '京 now']);
  expect(xml.match(/<w:rt>/g)).toHaveLength(2);
  expect(xml.match(/<w:rubyPr>/g)).toHaveLength(2);
});

test('text beside the guide in one run stays in its place', () => {
  const mixed = `<w:r><w:rPr><w:b/></w:rPr><w:t>a</w:t>${ruby(run('漢') + run('字'), 'かんじ')}<w:t>b</w:t></w:r>`;
  const part = load(mixed);
  expect(texts(part)).toEqual(['a漢字b']);
  const { xml } = edit(part);
  expect(xml.match(/<w:b\/>/g)).toHaveLength(3);
  expect(texts(load(xml.slice(xml.indexOf('<w:p>') + 5, xml.indexOf('</w:p>'))))).toEqual([
    'a漢字b',
  ]);
});
