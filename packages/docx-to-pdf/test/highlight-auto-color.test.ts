/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/docx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Automatic text colour follows the fill behind the text: a named highlight paints in place of
// the run's shading, so dark run shading under a light highlight keeps the text black. Behind a
// run without shading stand its paragraph, its cell and its text box, the nearest one first.
import { expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { PDFDocument, PDFRawStream, decodePDFRawStream } from 'pdf-lib';
import { createFontSource } from '@docx-editor.dev/core/editor';
import { exportPdf } from '../src/index.ts';
import { docx } from './fixture.ts';

const FAMILY = 'DejaVu Sans';
const bytes = new Uint8Array(
  readFileSync(
    new URL('../../core/src/layout/__tests__/fixtures/fonts/DejaVuSans.ttf', import.meta.url)
  )
);
const source = createFontSource(bytes, { family: FAMILY, weight: 400, style: 'normal' });
if ('failure' in source) throw new Error(JSON.stringify(source.failure));
const fontSource = source.source;

/** The fill colours the page content sets, in order. */
const fills = (runProperties: string, paragraphProperties = '') =>
  fillsOf(paragraph(runProperties, paragraphProperties));

const paragraph = (runProperties = '', paragraphProperties = '') =>
  `<w:p><w:pPr>${paragraphProperties}</w:pPr>` +
  `<w:r><w:rPr>${runProperties}</w:rPr><w:t>Text</w:t></w:r></w:p>`;

async function fillsOf(body: string): Promise<string[]> {
  const result = await exportPdf(docx(body), {
    useSystemFonts: false,
    fonts: { sources: [fontSource], defaultFont: { family: FAMILY, sizeHalfPoints: 22 } },
  });
  const parsed = await PDFDocument.load(result.bytes);
  const commands = parsed.context
    .enumerateIndirectObjects()
    .flatMap(([, object]) =>
      object instanceof PDFRawStream
        ? [new TextDecoder().decode(decodePDFRawStream(object).decode())]
        : []
    )
    .join('\n');
  return [...commands.matchAll(/([\d.]+ [\d.]+ [\d.]+) rg/g)].map((match) => match[1]!);
}

const DARK_RUN = '<w:shd w:val="clear" w:color="auto" w:fill="000000"/>';
const YELLOW = '<w:highlight w:val="yellow"/>';

test('dark run shading alone turns automatic text white', async () => {
  expect(await fills(DARK_RUN)).toContain('1 1 1');
});

test('a named highlight over dark run shading keeps automatic text black', async () => {
  const colours = await fills(`${YELLOW}${DARK_RUN}`);
  expect(colours).toContain('1 1 0');
  expect(colours).not.toContain('1 1 1');
});

test('a named highlight leaves dark paragraph shading in charge', async () => {
  expect(await fills(YELLOW, DARK_RUN)).toContain('1 1 1');
});

const cell = (fill: string, content: string) =>
  '<w:tbl><w:tblPr><w:tblW w:w="4000" w:type="dxa"/></w:tblPr><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>' +
  `<w:tr><w:tc><w:tcPr><w:tcW w:w="4000" w:type="dxa"/><w:shd w:val="clear" w:color="auto" w:fill="${fill}"/></w:tcPr>${content}</w:tc></w:tr></w:tbl><w:p/>`;

test('a dark cell turns automatic text white, and a light paragraph in it black again', async () => {
  expect(await fillsOf(cell('1F3864', paragraph()))).toContain('1 1 1');
  const light = '<w:shd w:val="clear" w:color="auto" w:fill="FFFF99"/>';
  expect(await fillsOf(cell('1F3864', paragraph('', light)))).not.toContain('1 1 1');
});

const box = (fill: string, style = '') =>
  '<w:p><w:r><w:drawing><wp:inline xmlns:wp="http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing" distT="0" distB="0" distL="0" distR="0">' +
  '<wp:extent cx="2000000" cy="600000"/><wp:docPr id="1" name="Box"/><a:graphic xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">' +
  '<a:graphicData uri="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:wsp xmlns:wps="http://schemas.microsoft.com/office/word/2010/wordprocessingShape"><wps:cNvSpPr/>' +
  '<wps:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="2000000" cy="600000"/></a:xfrm><a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>' +
  `<a:solidFill><a:srgbClr val="${fill}"/></a:solidFill></wps:spPr>${style}<wps:txbx><w:txbxContent>${paragraph()}</w:txbxContent></wps:txbx><wps:bodyPr/></wps:wsp>` +
  '</a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';

test('text in a dark box is white, and in a shape it has the colour of the shape style', async () => {
  expect(await fillsOf(box('000000'))).toContain('1 1 1');
  expect(await fillsOf(box('4472C4'))).not.toContain('1 1 1');
  const style =
    '<wps:style><a:lnRef idx="0"/><a:fillRef idx="0"/><a:effectRef idx="0"/><a:fontRef idx="minor"><a:srgbClr val="FFFFFF"/></a:fontRef></wps:style>';
  expect(await fillsOf(box('4472C4', style))).toContain('1 1 1');
});
