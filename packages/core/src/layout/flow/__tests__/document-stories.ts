// Random documents with sections, columns, headers and notes, for the layout entry.

import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../../store/package/note-properties.ts';
import {
  createFixedMeasurer,
  enumerateDocumentSections,
  layoutHeaderFooterStory,
  type SemanticLayout,
} from '../../index.ts';
import type { NotesLayoutInput } from '../../note-layout-input.ts';
import type { PageFurniture } from '../../semantic-layout.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(6, 14);

function load(xml: string, name: string): OoxmlPart {
  const read = readOoxmlPart(xml, { name, contentType: 'app/xml' });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}
const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (code: string) =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run('1')}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;

/** A header or footer of so many lines. The first shows the numbers of its page. */
export function furnitureStory(kind: 'hdr' | 'ftr', name: string, lines: number) {
  const content = Array.from(
    { length: lines },
    (_, at) =>
      `<w:p>${run(`${name} ${at} `)}${at === 0 ? field('PAGE') + run(' of ') + field('NUMPAGES') + run(' in ') + field('SECTIONPAGES') : ''}</w:p>`
  ).join('');
  const part = load(`<w:${kind} xmlns:w="${W}">${content}</w:${kind}>`, `/word/${name}.xml`);
  return layoutHeaderFooterStory(part, 280, measurer, 'test');
}

export interface Wanted {
  readonly sections?: boolean;
  readonly columns?: boolean;
  readonly headers?: boolean;
  readonly notes?: boolean;
  /** Half of the references name an earlier note, some with a mark of their own. */
  readonly repeats?: boolean;
}

/** `length`: sections with that many times as many paragraphs. */
export function document(seed: number, wanted: Wanted, length = 1) {
  const random = randomFrom(seed);
  const share = (percent: number): boolean => random(100) < percent;
  const count = wanted.sections ? 1 + random(4) : 1;
  const furniture: PageFurniture[] = [];
  const evenAndOddHeaders = !!wanted.headers && share(40);
  const notes = { footnote: '', endnote: '' };
  const counts = { footnote: 0, endnote: 0 };
  const reference = (): string => {
    const kind = share(70) ? 'footnote' : 'endnote';
    if (wanted.repeats && counts[kind] > 0 && share(50)) {
      const id = 1 + random(counts[kind]);
      return share(20)
        ? `<w:r><w:${kind}Reference w:id="${id}" w:customMarkFollows="1"/><w:t>*</w:t></w:r>`
        : `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
    }
    const id = (counts[kind] += 1);
    const mark = wanted.repeats ? `<w:r><w:${kind}Ref/></w:r>` : '';
    notes[kind] +=
      `<w:${kind} w:id="${id}"><w:p>${mark}${run('note words '.repeat(1 + random(12)))}</w:p></w:${kind}>`;
    return `<w:r><w:${kind}Reference w:id="${id}"/></w:r>`;
  };
  let body = '';
  for (let section = 0; section < count; section += 1) {
    const titlePage = !!wanted.headers && share(40);
    const stories = (kind: 'hdr' | 'ftr') =>
      new Map(
        (['default', 'first', 'even'] as const)
          .filter(() => wanted.headers && share(70))
          .map((variant) => [
            variant,
            furnitureStory(kind, `${kind}${section}${variant}`, 1 + random(3)),
          ])
      );
    furniture.push({ titlePage, evenAndOddHeaders, headers: stories('hdr'), footers: stories('ftr') });
    const type = ['', 'nextPage', 'oddPage', 'evenPage', 'continuous', 'continuous'][random(6)]!;
    const columns = wanted.columns && share(50) ? `<w:cols w:num="${2 + random(2)}" w:space="200" w:sep="${random(2)}"/>` : '';
    const sectPr = `<w:sectPr>${type ? `<w:type w:val="${type}"/>` : ''}<w:pgSz w:w="6000" w:h="${share(80) ? 4400 : 4000}"/><w:pgMar w:top="300" w:right="200" w:bottom="300" w:left="200" w:header="100" w:footer="100" w:gutter="0"/>${share(25) ? `<w:pgNumType w:start="${1 + random(9)}"/>` : ''}${columns}${titlePage ? '<w:titlePg/>' : ''}</w:sectPr>`;
    const paragraphs = (1 + random(18)) * length;
    for (let at = 0; at < paragraphs; at += 1) {
      const ends = at === paragraphs - 1 && section < count - 1;
      const properties = `${share(12) ? '<w:keepNext/>' : ''}<w:spacing w:before="${random(3) * 60}" w:after="${random(3) * 80}"/>${ends ? sectPr : ''}`;
      const text = run('words of text '.repeat(1 + random(12)));
      body += `<w:p><w:pPr>${properties}</w:pPr>${text}${wanted.notes && share(20) ? reference() + run(' after it') : ''}</w:p>`;
    }
    if (section === count - 1) body += sectPr;
  }
  const part = load(
    `<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`,
    '/word/document.xml'
  );
  const sections = enumerateDocumentSections(part);
  const [footnotes, endnotes] = [resolveFootnoteProperties(), resolveEndnoteProperties()];
  const input: NotesLayoutInput = {
    footnotesPart: load(
      `<w:footnotes xmlns:w="${W}">${notes.footnote}</w:footnotes>`,
      '/word/footnotes.xml'
    ),
    endnotesPart: load(
      `<w:endnotes xmlns:w="${W}">${notes.endnote}</w:endnotes>`,
      '/word/endnotes.xml'
    ),
    documentFootnoteProps: footnotes,
    documentEndnoteProps: endnotes,
    footnotePropsBySection: sections.map(() => footnotes),
    endnotePropsBySection: sections.map(() => endnotes),
    measurer,
    compatibilityMode: 15,
    producer: 'notes',
  };
  const options = {
    measurer,
    compatibilityMode: 15,
    evenAndOddHeaders,
    ...(wanted.headers ? { sectionFurniture: furniture } : {}),
    ...(wanted.notes ? { notes: input } : {}),
  };
  return { part, options };
}

/** The records without what names a pass, as numbers of three places. */
export const shown = ({ pages }: SemanticLayout) =>
  pages.map(
    (page) =>
      JSON.parse(
        JSON.stringify(page, (key, value: unknown) =>
          key === 'fragmentIndex'
            ? Number(value) > 0
            : typeof value === 'number'
              ? Math.round(value * 100) / 100
              : key === 'id' && typeof value === 'string'
                ? value
                    .replace(/:occ:.*$/s, ':occ')
                    .replace(/^(line:.*):\d+(:\d+(?::occ)?)$/, '$1$2')
                    .replace(/#f[1-9]\d*$/, '#f+')
                : value
        )
      ) as Record<string, unknown>
  );
