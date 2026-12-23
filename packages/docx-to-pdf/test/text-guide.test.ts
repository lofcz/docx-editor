/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/docx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { expect, test } from 'bun:test';
import { getDocument } from 'pdfjs-dist/legacy/build/pdf.mjs';
import { exportPdf } from '../src/index.ts';
import { docx } from './fixture.ts';

const run = (text: string, halfPoints: number) =>
  `<w:r><w:rPr><w:sz w:val="${halfPoints}"/></w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;

test('a phonetic guide prints above its text', async () => {
  const guided = `<w:r><w:ruby><w:rubyPr><w:rubyAlign w:val="center"/><w:hps w:val="10"/><w:hpsRaise w:val="22"/></w:rubyPr><w:rt>${run('small', 10)}</w:rt><w:rubyBase>${run('LARGE', 24)}</w:rubyBase></w:ruby></w:r>`;
  const { bytes } = await exportPdf(
    docx(`<w:p>${run('before ', 24)}${guided}${run(' after', 24)}</w:p>`),
    { useSystemFonts: false }
  );
  const pdf = await getDocument({ data: bytes.slice(), useSystemFonts: false }).promise;
  try {
    const { items } = await (await pdf.getPage(1)).getTextContent();
    const placed = items.flatMap((item) =>
      'str' in item && item.str.trim()
        ? [{ text: item.str.trim(), x: item.transform[4], y: item.transform[5], width: item.width }]
        : []
    );
    const at = (text: string) => placed.find((item) => item.text === text)!;
    const [guide, base] = [at('small'), at('LARGE')];
    // `w:hpsRaise` is in half points.
    expect(guide.y - base.y).toBeCloseTo(11, 1);
    expect(guide.x + guide.width / 2).toBeCloseTo(base.x + base.width / 2, 0);
    expect(placed.filter(({ y }) => Math.abs(y - base.y) < 0.1).map(({ text }) => text)).toEqual([
      'before',
      'LARGE',
      'after',
    ]);
  } finally {
    await pdf.loadingTask.destroy();
  }
});
