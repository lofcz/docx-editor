import { expect, test } from 'bun:test';
import { exportMarkdown } from '../src/index.ts';
import { docx } from './fixture.ts';

const run = (text: string, properties = '') =>
  `<w:r><w:rPr>${properties}</w:rPr><w:t xml:space="preserve">${text}</w:t></w:r>`;
const script = (place: string) => `<w:vertAlign w:val="${place}"/>`;
const source = docx(
  `<w:p>${run('CO')}${run('2', script('subscript'))}${run(' and x')}${run('n', '<w:i/>' + script('superscript'))}${run('+1', script('superscript'))}${run(' off', script('baseline'))}</w:p>`
);

test('raised and lowered runs are tags only when the caller asks', async () => {
  expect((await exportMarkdown(source)).markdown).toBe('CO2 and x*n*\\+1 off');
  expect((await exportMarkdown(source, { scriptTags: true })).markdown).toBe(
    'CO<sub>2</sub> and x<sup>*n*\\+1</sup> off'
  );
}, 30_000);
