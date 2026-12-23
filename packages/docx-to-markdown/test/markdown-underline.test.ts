import { expect, test } from 'bun:test';
import { exportMarkdown } from '../src/index.ts';
import { docx } from './fixture.ts';

const run = (text: string, properties = '') =>
  `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const source = docx(
  `<w:p>${run('Plain ')}${run('under ', '<w:u w:val="single"/>')}${run('both', '<w:b/><w:u w:val="single"/>')}${run(' bold ', '<w:b/>')}${run('off', '<w:u w:val="none"/>')}</w:p>`
);

test('underlined runs are tags only when the caller asks', async () => {
  expect((await exportMarkdown(source)).markdown).toBe('Plain under **both bold** off');
  expect((await exportMarkdown(source, { underlineTags: true })).markdown).toBe(
    'Plain <u>under</u> <u>**both**</u> **bold** off'
  );
}, 30_000);
