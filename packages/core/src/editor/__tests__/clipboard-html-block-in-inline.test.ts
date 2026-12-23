// An inline element of the clipboard HTML that holds blocks: Google Docs wraps every copied
// selection in one `<b>`, web pages link whole cards, and wrappers of any name pass their text
// formatting on.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { projectExternalHtml } from '../clipboard-html-read.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { strFromU8 } from '../../store/package/zip.ts';

function project(html: string): { readonly body: string; readonly rels: string } {
  const projected = projectExternalHtml(html);
  if (!projected.ok) throw new Error(`projection refused: ${projected.reason}`);
  const read = readOoxmlPackage(projected.fragmentBytes);
  if (!read.ok) throw new Error(`read-back refused: ${read.reason}`);
  const xml = serializeOoxmlPart(read.package.parts.get(read.package.mainDocumentPart)!);
  return {
    body: xml.slice(xml.indexOf('<w:body>') + 8, xml.indexOf('</w:body>')),
    rels: strFromU8(read.package.partBytes.get('/word/_rels/document.xml.rels')!),
  };
}

const paragraphs = (body: string): string[] =>
  body
    .replaceAll('<w:p/>', '<w:p></w:p>')
    .split('</w:p>')
    .map((part) => part.replace(/<[^>]+>/g, ''));
const count = (body: string, tag: string): number => body.split(`<w:${tag}>`).length - 1;

test('a Google Docs selection keeps its headings, paragraphs, lists and tables', () => {
  const span = (text: string, more = '') =>
    `<span style="font-size:11pt;font-family:Arial,sans-serif;font-weight:400;${more}">${text}</span>`;
  const { body } = project(
    '<meta charset="utf-8"><b style="font-weight:normal;" id="docs-internal-guid-1">' +
      `<h1 dir="ltr">${span('Title')}</h1><p dir="ltr">${span('First ')}${span('bold', 'font-weight:700;')}</p>` +
      `<ul><li dir="ltr"><p dir="ltr">${span('Item')}</p></li><li><p>${span('Next')}</p></li></ul>` +
      `<div dir="ltr"><table><tbody><tr><td><p>${span('Cell')}</p></td></tr></tbody></table></div><br />` +
      `<p dir="ltr">${span('Last')}</p></b><br class="Apple-interchange-newline">`
  );
  expect(paragraphs(body)).toEqual(['Title', 'First bold', 'Item', 'Next', 'Cell', '', 'Last', '']);
  expect(count(body, 'tbl')).toBe(1);
  expect(count(body, 'numPr')).toBe(2);
  expect(body).toContain('<w:pStyle w:val="Heading1"/>');
  // The empty line under the table is one line, and the copy's end mark is none.
  expect(body).not.toContain('<w:br/>');
  expect(body).toContain('<w:b/>');
});

test('the formatting of an inline element goes on in every block inside, at any depth', () => {
  const { body } = project(
    '<strong><span style="color:#cc0000"><p>one</p><em><p>two</p></em></span></strong><p>three</p>'
  );
  const [one, two, three] = body.split('</w:p>');
  for (const part of [one!, two!]) {
    expect(part).toContain('<w:b/>');
    expect(part).toContain('<w:color w:val="CC0000"/>');
  }
  expect(two).toContain('<w:i/>');
  expect(three).not.toContain('<w:rPr>');
});

test('a link around blocks links the text of each block', () => {
  const { body, rels } = project(
    '<p>before</p><a href="https://page.example/card" name="card"><h2>Card</h2><p>Text</p></a><p>after</p>'
  );
  expect(paragraphs(body)).toEqual(['before', 'Card', 'Text', 'after', '']);
  expect(body.split('<w:hyperlink ').length - 1).toBe(2);
  expect(rels.split('https://page.example/card').length - 1).toBe(1);
  expect(body.split('</w:p>')[3]).not.toContain('<w:hyperlink');
  expect(body).toContain('<w:bookmarkStart');
});

test('a tracked insertion around blocks inserts each paragraph with its mark', () => {
  const { body } = project(
    '<ins cite="mailto:Ada" datetime="2026-01-02T03:04"><p>one</p><p>two</p></ins><p>three</p>'
  );
  const [one, two, three] = body.split('</w:p>');
  for (const part of [one!, two!]) {
    expect(part).toMatch(/<w:rPr><w:ins [^>]*w:author="Ada"[^>]*\/><\/w:rPr><\/w:pPr><w:ins /);
  }
  expect(three).not.toContain('<w:ins');
});

test('a page section hands its text formatting to the blocks inside', () => {
  const { body } = project(
    '<section style="color: rgb(34, 34, 34); font-family: Georgia, serif"><h2>Head</h2><p>Text</p></section>'
  );
  expect(body.split('<w:color w:val="222222"/>').length - 1).toBe(2);
  expect(body.split('w:ascii="Georgia"').length - 1).toBe(2);
});

test('a line break that ends a block shows no line of its own', () => {
  const { body } = project(
    '<div>one<br></div><div><br></div><p>two<br>three</p><figure><p>four</p><figcaption>five</figcaption></figure>'
  );
  expect(paragraphs(body)).toEqual(['one', '', 'twothree', 'four', 'five', '']);
  expect(body.split('<w:br/>').length - 1).toBe(1);
});
