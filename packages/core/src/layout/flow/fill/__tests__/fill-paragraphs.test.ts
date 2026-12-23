// The filler gives the pages of the old driver, for random stories of paragraphs.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../index.ts';
import { buildStyleCascadeTable } from '../../../style-cascade.ts';
import { randomFrom } from '../../__tests__/toy-story.ts';
import { fillStory, filledParts, flowBlocks, laidParts } from './box-source.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 260,
  height: 220,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string) {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const styles = buildStyleCascadeTable(
  load(
    `<w:styles xmlns:w="${W}"><w:style w:type="paragraph" w:styleId="A"/><w:style w:type="paragraph" w:styleId="B"/></w:styles>`,
    '/word/styles.xml'
  ).root
);

const BOX =
  '<w:top w:val="single" w:sz="8" w:space="4"/><w:between w:val="single" w:sz="8" w:space="0"/><w:bottom w:val="single" w:sz="12" w:space="2"/>';

function story(seed: number): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const words = (count: number) => 'words of text '.repeat(count);
  const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  return Array.from({ length: 4 + random(26) }, () => {
    const properties = [
      share(50) ? `<w:pStyle w:val="${share(50) ? 'A' : 'B'}"/>` : '',
      share(25) ? '<w:keepNext/>' : '',
      share(12) ? '<w:keepLines/>' : '',
      share(6) ? '<w:pageBreakBefore/>' : '',
      share(15) ? '<w:widowControl w:val="0"/>' : '',
      share(20) ? `<w:pBdr>${BOX}</w:pBdr>` : '',
      `<w:spacing w:before="${random(4) * 60}" w:after="${random(4) * 80}" w:line="${240 + random(3) * 60}" w:lineRule="auto"/>`,
      share(25) ? '<w:contextualSpacing/>' : '',
    ].join('');
    const text = share(8)
      ? ''
      : (share(5) ? pageBreak : '') +
        run(words(1 + random(share(10) ? 60 : 12))) +
        (share(5) ? pageBreak + (share(50) ? run(words(3)) : '') : '');
    return `<w:p><w:pPr>${properties}</w:pPr>${text}</w:p>`;
  }).join('');
}

function bothWays(body: string, compatibilityMode: number) {
  const part = load(
    `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
    '/word/document.xml'
  );
  const session = createLayoutSession();
  const layout = layoutSemanticDocument(part, 1, {
    measurer,
    geometry,
    session,
    compatibilityMode,
    styleCascade: styles,
  });
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks = flowBlocks(session, rules);
  return {
    old: laidParts(layout),
    filled: filledParts(fillStory(blocks, rules, geometry), blocks),
  };
}

test('random stories of paragraphs break where the old driver breaks them', () => {
  for (let seed = 1; seed <= 60; seed += 1)
    for (const mode of [15, 12]) {
      const { old, filled } = bothWays(story(seed), mode);
      expect({ seed, mode, pages: filled }).toEqual({ seed, mode, pages: old });
    }
}, 120_000);
