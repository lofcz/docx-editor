// Stories of sections with columns.

import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { createFixedMeasurer } from '../../../../index.ts';
import type { SemanticLayoutOptions } from '../../../../semantic-layout-options.ts';
import { randomFrom } from '../../../__tests__/toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(body: string) {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

export function columnDocument(body: string, compatibilityMode: number) {
  const options: SemanticLayoutOptions = { measurer, compatibilityMode };
  return { part: load(body), options };
}

/** The properties of a section on a page with 200 points of text height. */
export const sectionProperties = (
  type: 'continuous' | 'nextPage',
  { columns = 1, space = 200, left = 200 } = {}
): string =>
  `<w:sectPr><w:type w:val="${type}"/><w:pgSz w:w="8200" w:h="4400"/>` +
  `<w:pgMar w:top="200" w:right="200" w:bottom="200" w:left="${left}" w:header="0" w:footer="0" w:gutter="0"/>` +
  `<w:cols w:num="${columns}" w:space="${space}"/></w:sectPr>`;

/**
 * Sections of paragraphs with one to three columns. The last paragraph of each holds text, or
 * with `emptyMarks` mostly nothing but the mark of its section.
 */
export function randomStory(seed: number, { emptyMarks = false } = {}): string {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const lineBreak = (type: string) => `<w:r><w:br w:type="${type}"/></w:r>`;
  const section = () => {
    const columns = 1 + random(3);
    const left = share(20) ? 400 : 200;
    const type = share(70) ? 'continuous' : 'nextPage';
    return sectionProperties(type, { columns, left, space: 200 + random(2) * 200 });
  };
  const paragraph = (sectPr: string): string => {
    const properties = [
      share(20) ? '<w:keepNext/>' : '',
      share(12) ? '<w:keepLines/>' : '',
      // Alone on a page, such a mark stands in the second column of the old driver (columns.test).
      share(5) && sectPr === '' ? '<w:pageBreakBefore/>' : '',
      share(15) ? '<w:widowControl w:val="0"/>' : '',
      `<w:spacing w:before="${random(4) * 60}" w:after="${random(4) * 80}"/>`,
      sectPr,
    ].join('');
    const words = (count: number) => run('words of text '.repeat(count));
    const cut = share(6) ? lineBreak(share(60) ? 'column' : 'page') + words(2) : '';
    // An empty paragraph in front of a page break that another program recorded.
    const recorded = emptyMarks && share(25);
    const above = recorded
      ? `<w:p><w:pPr><w:spacing w:before="0" w:after="${random(4) * 80}"/></w:pPr></w:p>`
      : '';
    const text = words(1 + random(12));
    const opening = recorded ? text.replace('<w:r>', '<w:r><w:lastRenderedPageBreak/>') : text;
    return `${above}<w:p><w:pPr>${properties}</w:pPr>${opening}${cut}</w:p>`;
  };
  /** The paragraph that ends a section: text, or an empty mark, at times after a page break. */
  const closing = (): string => {
    if (!emptyMarks || share(20)) return paragraph(section());
    const properties = [
      share(10) ? '<w:pageBreakBefore/>' : '',
      share(10) ? '<w:shd w:val="clear" w:color="auto" w:fill="FFFF00"/>' : '',
      `<w:spacing w:before="${random(4) * 60}" w:after="${random(4) * 80}"/>`,
      share(10) ? '<w:rPr><w:vanish/></w:rPr>' : '',
      section(),
    ].join('');
    const above = share(25) ? `<w:p>${run('words of text ')}${lineBreak('page')}</w:p>` : '';
    return `${above}<w:p><w:pPr>${properties}</w:pPr></w:p>`;
  };
  const count = 1 + random(4);
  const sections = Array.from({ length: count }, (_, at) => {
    // The last section has no paragraph of its own that ends it, so it holds at least one.
    const least = at + 1 === count ? 1 : 0;
    const length = emptyMarks ? least + random(5) : 1 + random(9);
    return Array.from({ length }, () => paragraph(''));
  });
  return (
    sections
      .map((paragraphs, at) =>
        at + 1 === sections.length ? paragraphs.join('') : [...paragraphs, closing()].join('')
      )
      .join('') + section()
  );
}
