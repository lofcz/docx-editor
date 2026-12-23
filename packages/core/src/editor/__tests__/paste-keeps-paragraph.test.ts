// The paragraph (`w:p`, ECMA-376 Part 1 §17.3.1.22) at the caret keeps its list, level and style
// when formatted paragraphs are pasted into it. The pasted text joins it, the whole paragraphs
// between bring their own properties, and one undo takes everything back.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { serializeOoxmlPart } from '@docx-editor.dev/core/store';
import { mountPaginatedSurface, type PaginatedSurface } from '../paginated-surface.ts';

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OD = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const WML = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const run = (text: string) => (text ? `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>` : '');
const item = (text: string, extra = '') =>
  '<w:p><w:pPr><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>' +
  `<w:jc w:val="right"/>${extra}</w:pPr>${run(text)}</w:p>`;
const plain = (text: string) => `<w:p>${run(text)}</w:p>`;
const heading = (text: string) => `<w:p><w:pPr><w:pStyle w:val="Title"/></w:pPr>${run(text)}</w:p>`;

function open(body: string, author?: string): PaginatedSurface {
  const bytes = zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>` +
        `<Override PartName="/word/document.xml" ContentType="${WML}.document.main+xml"/>` +
        `<Override PartName="/word/styles.xml" ContentType="${WML}.styles+xml"/>` +
        `<Override PartName="/word/numbering.xml" ContentType="${WML}.numbering+xml"/></Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OD}/styles" Target="styles.xml"/>` +
        `<Relationship Id="rId2" Type="${OD}/numbering" Target="numbering.xml"/></Relationships>`
    ),
    'word/styles.xml': strToU8(
      `<w:styles ${W}><w:style w:type="paragraph" w:styleId="Title"><w:name w:val="Title"/></w:style></w:styles>`
    ),
    'word/numbering.xml': strToU8(
      `<w:numbering ${W}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/>` +
        '<w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:pPr><w:ind w:left="720" w:hanging="360"/></w:pPr></w:lvl></w:abstractNum>' +
        '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>'
    ),
    'word/document.xml': strToU8(`<w:document ${W}><w:body>${body}</w:body></w:document>`),
  });
  const mounted = mountPaginatedSurface(document.createElement('div'), bytes, {
    scale: 1,
    ...(author ? { author } : {}),
  });
  if (!mounted.ok) throw new Error(mounted.reason);
  return mounted.surface;
}

const xmlOf = (surface: PaginatedSurface) => serializeOoxmlPart(surface.session.part());

/** Each paragraph as `number|style|alignment|text`; the number is counted along the body. */
function paragraphs(surface: PaginatedSurface): string[] {
  let number = 0;
  return [...xmlOf(surface).matchAll(/<w:p[ >].*?<\/w:p>/gs)].map(([xml]) => {
    const listed = /<w:numId w:val="1"\/>/.test(xml);
    const style = /<w:pStyle w:val="([^"]*)"/.exec(xml)?.[1] ?? '';
    const align = /<w:jc w:val="([^"]*)"/.exec(xml)?.[1] ?? '';
    const text = [...xml.matchAll(/<w:t(?: [^>]*)?>([^<]*)/g)].map((match) => match[1]).join('');
    return [listed ? String(++number) : '-', style, align, text].join('|');
  });
}

const TEXTS = ['ONE', 'TWO', 'THREE'];
const HTML = '<p><b>ONE</b></p><p style="text-align:center">TWO</p><p>THREE</p>';

/** Paste at `offset` of the paragraph `index`, read the result, and check that one undo is enough. */
function pasteAt(body: string, index: number, offset: number, html: string | null = HTML) {
  const surface = open(body);
  const before = xmlOf(surface);
  const paragraphId = surface.session.paragraphIds()[index]!;
  surface.setSelection({ anchor: { paragraphId, offset }, head: { paragraphId, offset } });
  surface.pasteRich(TEXTS.join('\n'), html);
  const after = paragraphs(surface);
  const xml = xmlOf(surface);
  surface.undo();
  expect(xmlOf(surface)).toBe(before);
  return { after, xml };
}

describe('formatted paragraphs pasted into a paragraph', () => {
  const list = item('first') + item('second') + item('share ideas') + item('last');
  const kept = ['1||right|first', '2||right|second'];

  test('at the end of a list item, the item keeps its number and the others are as pasted', () => {
    const { after, xml } = pasteAt(list, 2, 11);
    expect(after).toEqual([
      ...kept,
      '3||right|share ideasONE',
      '-||center|TWO',
      '-|||THREE',
      '4||right|last',
    ]);
    expect(xml).toMatch(/<w:rPr><w:b\/><\/w:rPr><w:t[^>]*>ONE</);
  });

  test('in the middle of a list item, both halves stay items', () => {
    expect(pasteAt(list, 2, 5).after).toEqual([
      ...kept,
      '3||right|shareONE',
      '-||center|TWO',
      '4||right|THREE ideas',
      '5||right|last',
    ]);
  });

  test('at the start of a list item, the pasted paragraphs go before it', () => {
    const after = pasteAt(list, 2, 0).after;
    expect(after.slice(0, 4)).toEqual([...kept, '-|||ONE', '-||center|TWO']);
    expect(after.slice(4)).toEqual(['3||right|THREEshare ideas', '4||right|last']);
  });

  test('in an empty list item, the first paragraph takes the number', () => {
    expect(pasteAt(item('first') + item(''), 1, 0).after).toEqual([
      '1||right|first',
      '2||right|ONE',
      '-||center|TWO',
      '-|||THREE',
    ]);
  });

  test('a pasted heading replaces an empty list item and stays a heading', () => {
    const html = '<h2>ONE</h2><p>TWO</p><p>THREE</p>';
    expect(pasteAt(item('first') + item(''), 1, 0, html).after).toEqual([
      '1||right|first',
      '-|Heading2||ONE',
      '-|||TWO',
      '-|||THREE',
    ]);
  });

  test('in a list item of a table cell', () => {
    const table =
      '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc><w:tcPr/>' +
      `${item('cell item')}</w:tc></w:tr></w:tbl>${plain('after')}`;
    expect(pasteAt(table, 0, 9).after).toEqual([
      '1||right|cell itemONE',
      '-||center|TWO',
      '-|||THREE',
      '-|||after',
    ]);
  });

  test('in a heading, the heading keeps its style on both sides', () => {
    expect(pasteAt(heading('my title'), 0, 8).after).toEqual([
      '-|Title||my titleONE',
      '-||center|TWO',
      '-|||THREE',
    ]);
    expect(pasteAt(heading('my title'), 0, 2).after).toEqual([
      '-|Title||myONE',
      '-||center|TWO',
      '-|Title||THREE title',
    ]);
  });

  test('a pasted heading joins the text of a paragraph and does not turn it into a heading', () => {
    const html = '<h2>ONE</h2><p style="text-align:center">TWO</p><p>THREE</p>';
    expect(pasteAt(plain('my text'), 0, 7, html).after).toEqual([
      '-|||my textONE',
      '-||center|TWO',
      '-|||THREE',
    ]);
  });

  test('in an empty paragraph, the pasted heading stays a heading', () => {
    const html = '<h2>ONE</h2><p style="text-align:center">TWO</p><p>THREE</p>';
    expect(pasteAt(plain(''), 0, 0, html).after).toEqual([
      '-|Heading2||ONE',
      '-||center|TWO',
      '-|||THREE',
    ]);
  });

  test('plain text continues the list, as before', () => {
    expect(pasteAt(list, 2, 11, null).after).toEqual([
      ...kept,
      '3||right|share ideasONE',
      '4||right|TWO',
      '5||right|THREE',
      '6||right|last',
    ]);
  });

  test('the section break of the paragraph stays behind the pasted text', () => {
    const section = '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/></w:sectPr>';
    const { xml } = pasteAt(item('ends here', section) + plain('next'), 0, 9);
    expect(xml.match(/<w:sectPr>/g)).toHaveLength(1);
    const holder = xml.split('</w:p>').find((entry) => entry.includes('<w:sectPr>'));
    expect(holder).toContain('THREE');
    expect(holder).not.toContain('<w:numPr>');
  });

  test('suggested, the item keeps its number and a rejection gives the paragraph back', () => {
    const surface = open(item('share ideas') + item('last'), 'Grace Hopper');
    surface.setEditingMode('suggest');
    const paragraphId = surface.session.paragraphIds()[0]!;
    surface.setSelection({
      anchor: { paragraphId, offset: 11 },
      head: { paragraphId, offset: 11 },
    });
    surface.pasteRich(TEXTS.join('\n'), HTML);
    expect(paragraphs(surface)[0]).toBe('1||right|share ideasONE');
    const marks = xmlOf(surface).match(/<w:rPr><w:ins [^>]*\/>/g);
    expect(marks).toHaveLength(2);
    surface.session.applyTreeOps([{ op: 'rejectAllRevisions' }]);
    expect(paragraphs(surface)).toEqual(['1||right|share ideas', '2||right|last']);
  });
});
