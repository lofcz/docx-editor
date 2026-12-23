import { expect, test } from 'bun:test';
import { exportMarkdown } from '../src/index.ts';
import { docx } from './fixture.ts';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const BREAK = '<w:r><w:br/></w:r>';
const line = async (...runs: string[]) =>
  (await exportMarkdown(docx(`<w:p>${runs.join('')}</w:p><w:p>${text('Next')}</w:p>`))).markdown;

test('a blank line inside a paragraph does not end it', async () => {
  expect(await line(text('one'), BREAK, BREAK, text('two'), BREAK, text('three'))).toBe(
    'one<br><br>two  \nthree\n\nNext'
  );
  expect(await line(text('one'), BREAK, text(' '), text(' '), BREAK, text('two'))).toBe(
    'one<br>  <br>two\n\nNext'
  );
  expect(await line('<w:r><w:t>one</w:t><w:br/><w:br/><w:t>two</w:t></w:r>')).toBe(
    'one<br><br>two\n\nNext'
  );
});

test('blank lines at the ends of a paragraph, and a paragraph of breaks alone, add nothing', async () => {
  expect((await line(BREAK, BREAK, text('one'), BREAK, BREAK)).split(/\s+/)).toEqual(['', 'one', 'Next']);
  expect(await line(BREAK, text('one'))).toBe('  \none\n\nNext');
  expect(await line(BREAK, BREAK)).not.toContain('<br>');
});
