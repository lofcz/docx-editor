// The filler gives the pages of the old driver, for random stories of paragraphs.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../../../index.ts';
import { buildStyleCascadeTable } from '../../../style-cascade.ts';
import {
  createBlockReservationState,
  type BlockInset,
  type BlockReservations,
} from '../../../block-reservations.ts';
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

/** Whether no keep rule can take back the first line of the paragraph after it was placed. */
const staysWhereItStarts = (paragraph: string): boolean =>
  !paragraph.includes('<w:keepLines/>') && paragraph.includes('<w:widowControl w:val="0"/>');

/**
 * Widgets of a host at some paragraphs: their own height, padding, and groups they cover. The old
 * driver loses the padding above a paragraph that a keep rule moves after its first line stood on
 * the page, so those have none here.
 */
function widgets(seed: number, body: string): BlockReservations | undefined {
  const paragraphs = body.split('</w:p>').slice(0, -1);
  const count = paragraphs.length;
  const random = randomFrom(seed + 5000);
  const heights = new Map<string, number>();
  const insets = new Map<string, BlockInset>();
  const groups: string[][] = [];
  const at = (place: number): string => `/word/document.xml#0.0.${place}`;
  const grouped = new Set<number>();
  for (let place = 0; place + 1 < count; place += 1)
    if (random(100) < 8) {
      groups.push([at(place), at(place + 1)]);
      grouped.add(place).add((place += 1));
    }
  for (let place = 0; place < count; place += 1) {
    if (random(100) < 15) heights.set(at(place), 10 + random(random(5) === 0 ? 300 : 90));
    if (random(100) < 25) {
      const top = staysWhereItStarts(paragraphs[place]!) && !grouped.has(place) ? random(3) * 8 : 0;
      insets.set(at(place), { left: 0, right: 0, top, bottom: random(3) * 9 });
    }
  }
  const state = createBlockReservationState();
  state.set(heights, groups);
  state.setInsets(insets);
  return state.option();
}

function bothWays(body: string, compatibilityMode: number, blockReservations?: BlockReservations) {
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
    comparedDriver: true,
    ...(blockReservations ? { blockReservations } : {}),
  });
  const rules = { compatibilityMode, spacesAddUp: false, markFollowsPageBreak: false };
  const blocks = flowBlocks(session, rules, blockReservations);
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

test('a widget of the host moves with its paragraph as in the old driver', () => {
  for (let seed = 1; seed <= 60; seed += 1)
    for (const mode of [15, 12]) {
      // After a break in the text the old driver does not ask which lines a kept paragraph gives.
      const body = story(seed).replaceAll('<w:r><w:br w:type="page"/></w:r>', '');
      const { old, filled } = bothWays(body, mode, widgets(seed, body));
      expect({ seed, mode, pages: filled }).toEqual({ seed, mode, pages: old });
    }
}, 120_000);

test('a paragraph that a keep rule moves to the next page takes the room above it along', () => {
  const text = (count: number, properties = '') =>
    `<w:p><w:pPr>${properties}</w:pPr><w:r><w:t>${'words of text '.repeat(count)}</w:t></w:r></w:p>`;
  const state = createBlockReservationState();
  state.setInsets(new Map([['/word/document.xml#0.0.1', { left: 0, right: 0, top: 16 }]]));
  const { filled } = bothWays(text(27) + text(12, '<w:keepLines/>'), 15, state.option());
  expect(
    filled.map((page) => page.map(([id, , , y, before]) => [id.slice(-1), y, before]))
  ).toEqual([[['0', 0, 0]], [['1', 0, 16]]]);
});
