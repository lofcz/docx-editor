import { expect, test } from 'bun:test';
import { micromark } from 'micromark';
import { gfm, gfmHtml } from 'micromark-extension-gfm';
import { exportMarkdown } from '../src/index.ts';
import { docx } from './fixture.ts';

const run = (text: string, properties = '') =>
  `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const line = (before: string, text: string, properties: string, after: string) =>
  `<w:p>${run(before)}${run(text, properties)}${run(after)}</w:p>`;

test('emphasis beside punctuation is written with delimiters wherever they work', async () => {
  const marks = { i: 'em', b: 'strong', strike: 'del' } as const;
  for (const [mark, tag] of Object.entries(marks))
    for (const [before, text, after, delimited] of [
      ['(', '-let-', ')', true],
      ['„', '(x)', '“', true],
      ['*', '!x!', '_', true],
      ['a ', '„x“', ', b', true],
      ['a', '„x“', 'b', false],
      ['(', '„x“', 'b', false],
    ] as const) {
      const { markdown } = await exportMarkdown(docx(line(before, text, `<w:${mark}/>`, after)));
      expect(markdown.includes(`<${tag}>`)).toBe(!delimited);
      const html = micromark(markdown, {
        allowDangerousHtml: true,
        extensions: [gfm()],
        htmlExtensions: [gfmHtml()],
      });
      expect(html).toBe(`<p>${before}<${tag}>${text}</${tag}>${after}</p>`);
    }
}, 60_000);
