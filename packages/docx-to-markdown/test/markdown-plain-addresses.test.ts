import { expect, test } from 'bun:test';
import { micromark } from 'micromark';
import { gfm, gfmHtml } from 'micromark-extension-gfm';
import { exportMarkdown } from '../src/index.ts';
import { docx } from './fixture.ts';

test('an address that is no link stays text, without the backslashes of its escapes', async () => {
  const { markdown } = await exportMarkdown(
    docx('<w:p><w:r><w:t>See https://a.example.cz/x-1 at 10:30.</w:t></w:r></w:p>')
  );
  expect(markdown).toBe('See https\\://a\\.example\\.cz/x-1 at 10:30\\.');
  expect(micromark(markdown, { extensions: [gfm()], htmlExtensions: [gfmHtml()] })).toBe(
    '<p>See https://a.example.cz/x-1 at 10:30.</p>'
  );
});
