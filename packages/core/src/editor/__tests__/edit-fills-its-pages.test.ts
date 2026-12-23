// An edit fills only the pages around it, whatever else the document holds.
//
// Notes, headers, comments, numbers and links reach the layout as inputs that are read from the
// document for every version. When one of them is a new object with the same content, the pages of
// the whole document can be filled again without any wrong result. So the filled pages are counted.

import { afterEach, expect, setDefaultTimeout, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { DocumentFlow } from '../../layout/flow/document-flow.ts';
import { paragraphTextOf } from '../../store/store/paragraph-model-text.ts';
import {
  mountedForOracle,
  pendingWork,
  runLayoutOracle,
  settled,
} from './settled-layout-oracle-fixture.ts';

setDefaultTimeout(120_000);

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
const OFFICE = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CHAPTERS = 30;
const MIDDLE = 15;

const run = (text: string): string => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
const field = (code: string, shows: string): string =>
  `<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> ${code} </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>${run(shows)}<w:r><w:fldChar w:fldCharType="end"/></w:r>`;
const paragraph = (content: string, properties = ''): string =>
  `<w:p><w:pPr>${properties}</w:pPr>${content}</w:p>`;

/** What a kind of document adds: to each chapter, and as parts of the package. */
interface Kind {
  /** Content after the text of the chapter's second paragraph. */
  readonly inline?: (chapter: number) => string;
  /** Blocks after its paragraphs. */
  readonly blocks?: (chapter: number) => string;
  readonly heading?: (chapter: number, text: string) => string;
  readonly headingProperties?: string;
  /** Properties of the section, which then ends with every tenth chapter. */
  readonly section?: string;
  readonly parts?: Readonly<Record<string, string>>;
}

const all = (make: (chapter: number) => string): string =>
  Array.from({ length: CHAPTERS }, (_, at) => make(at + 1)).join('');
const notes = (kind: 'footnote' | 'endnote'): string =>
  `<w:${kind}s ${NS}><w:${kind} w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:${kind}>${all((id) => `<w:${kind} w:id="${id}"><w:p>${run(`note ${id} `.repeat(9))}</w:p></w:${kind}>`)}</w:${kind}s>`;
const furniture = (kind: 'hdr' | 'ftr', content: string): string =>
  `<w:${kind} ${NS}><w:p>${content}</w:p></w:${kind}>`;

const KINDS: Readonly<Record<string, Kind>> = {
  text: {},
  'footnotes and endnotes': {
    inline: (id) =>
      `<w:r><w:footnoteReference w:id="${id}"/></w:r>${run(' and ')}<w:r><w:endnoteReference w:id="${id}"/></w:r>`,
    parts: { footnotes: notes('footnote'), endnotes: notes('endnote') },
  },
  'headers with the page count': {
    section:
      '<w:headerReference w:type="default" r:id="header1"/><w:footerReference w:type="default" r:id="footer1"/>',
    parts: {
      header1: furniture(
        'hdr',
        run('Page ') + field('PAGE', '1') + run(' of ') + field('NUMPAGES', '30')
      ),
      footer1: furniture('ftr', field('SECTIONPAGES', '10')),
    },
  },
  'a header with the heading of the page': {
    headingProperties: '<w:pStyle w:val="Heading1"/>',
    section: '<w:headerReference w:type="default" r:id="header1"/>',
    parts: { header1: furniture('hdr', field('STYLEREF "heading 1"', 'Chapter')) },
  },
  'a header with the heading of the page and the page count': {
    headingProperties: '<w:pStyle w:val="Heading1"/>',
    section: '<w:headerReference w:type="default" r:id="header1"/>',
    parts: {
      header1: furniture(
        'hdr',
        field('STYLEREF "heading 1"', 'Chapter') + run(' of ') + field('NUMPAGES', '30')
      ),
    },
  },
  comments: {
    inline: (id) =>
      `<w:commentRangeStart w:id="${id}"/>${run('noted')}<w:commentRangeEnd w:id="${id}"/><w:r><w:commentReference w:id="${id}"/></w:r>`,
    parts: {
      comments: `<w:comments ${NS}>${all((id) => `<w:comment w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:p>${run('why')}</w:p></w:comment>`)}</w:comments>`,
    },
  },
  'numbered headings and references': {
    headingProperties: '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/></w:numPr>',
    heading: (id, text) =>
      `<w:bookmarkStart w:id="${id}" w:name="mark${id}"/>${run(text)}<w:bookmarkEnd w:id="${id}"/>`,
    inline: (id) =>
      `${field(`REF mark${id} \\r \\h`, String(id))}${run(' on ')}${field(`PAGEREF mark${id}`, String(id))}`,
    parts: {
      numbering: `<w:numbering ${NS}><w:abstractNum w:abstractNumId="0"><w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1"/></w:lvl></w:abstractNum><w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num></w:numbering>`,
    },
  },
  'content controls, tables and links': {
    inline: (id) => `<w:hyperlink w:anchor="mark${id}">${run('see there')}</w:hyperlink>`,
    blocks: (id) =>
      `<w:sdt><w:sdtPr><w:id w:val="${id}"/><w:tag w:val="part${id}"/></w:sdtPr><w:sdtContent>${paragraph(run('controlled'))}</w:sdtContent></w:sdt>` +
      `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/></w:tblGrid><w:tr><w:tc><w:tcPr><w:tcW w:w="3000" w:type="dxa"/></w:tcPr>${paragraph(run('cell'))}</w:tc></w:tr></w:tbl>`,
  },
  'tracked changes': {
    inline: (id) =>
      `<w:ins w:id="${id}" w:author="Ada" w:date="2026-01-01T00:00:00Z">${run('new')}</w:ins><w:del w:id="${100 + id}" w:author="Ada" w:date="2026-01-01T00:00:00Z"><w:r><w:delText>old</w:delText></w:r></w:del>`,
  },
};
/** The kinds that can stand in one document. */
const EVERYTHING: Kind = {
  ...KINDS['numbered headings and references'],
  ...KINDS['headers with the page count'],
  inline: (id) =>
    ['footnotes and endnotes', 'comments', 'numbered headings and references', 'tracked changes']
      .map((name) => KINDS[name]!.inline!(id))
      .join(run(' ')),
  blocks: KINDS['content controls, tables and links']!.blocks!,
  parts: Object.assign({}, ...Object.values(KINDS).map(({ parts }) => parts)) as Record<
    string,
    string
  >,
};

const TYPES: Readonly<Record<string, string>> = { header1: 'header', footer1: 'footer' };

function docx({
  inline,
  blocks,
  heading,
  headingProperties,
  section,
  parts = {},
}: Kind): Uint8Array {
  const sectPr = `<w:sectPr>${section ?? ''}<w:pgSz w:w="8000" w:h="7000"/><w:pgMar w:top="1000" w:right="800" w:bottom="1000" w:left="800" w:header="300" w:footer="300" w:gutter="0"/></w:sectPr>`;
  const body = all((chapter) => {
    const ends = section && chapter % 10 === 0 && chapter < CHAPTERS ? sectPr : '';
    const opens = chapter % 10 === 1 && section ? '' : '<w:pageBreakBefore/>';
    const title = `Chapter ${chapter}`;
    return (
      paragraph(heading?.(chapter, title) ?? run(title), (headingProperties ?? '') + opens) +
      paragraph(
        run(`Text ${chapter} ${'with some words '.repeat(6)}`) + (inline?.(chapter) ?? '')
      ) +
      (blocks?.(chapter) ?? '') +
      paragraph(run('The last words of the chapter.'), ends)
    );
  });
  const file = (name: string): string => `word/${name}.xml`;
  const names = Object.keys(parts);
  const type = (name: string): string => TYPES[name] ?? name;
  const styles = `<w:styles ${NS}><w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/></w:style><w:style w:type="paragraph" w:styleId="Heading1"><w:name w:val="heading 1"/></w:style></w:styles>`;
  const own = { styles, ...parts };
  return zipSync(
    Object.fromEntries(
      Object.entries({
        '[Content_Types].xml': `<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${['styles', ...names].map((name) => `<Override PartName="/word/${name}.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${type(name)}+xml"/>`).join('')}</Types>`,
        '_rels/.rels': `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${OFFICE}/officeDocument" Target="word/document.xml"/></Relationships>`,
        'word/_rels/document.xml.rels': `<Relationships xmlns="${REL}">${['styles', ...names].map((name) => `<Relationship Id="${name}" Type="${OFFICE}/${type(name)}" Target="${name}.xml"/>`).join('')}</Relationships>`,
        'word/document.xml': `<w:document ${NS}><w:body>${body}${sectPr}</w:body></w:document>`,
        ...Object.fromEntries(Object.entries(own).map(([name, xml]) => [file(name), xml])),
      }).map(([name, xml]) => [name, strToU8(xml)])
    )
  );
}

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

const DOCUMENTS = [...Object.entries(KINDS), ['everything', EVERYTHING] as const];

for (const [name, kind] of DOCUMENTS)
  test(`${name}: random edits give the pages of a fresh layout`, async () => {
    const { failure, edits } = await runLayoutOracle(docx(kind), {
      seed: 7,
      steps: 16,
      compareEvery: 4,
    });
    expect(failure).toBeNull();
    expect(edits).toBeGreaterThan(8);
  });

for (const [name, kind] of DOCUMENTS)
  test(`${name}: an edit in the middle fills only the pages around it`, async () => {
    let filled = 0;
    const { step } = DocumentFlow.prototype;
    DocumentFlow.prototype.step = function (this: DocumentFlow) {
      const more = step.call(this);
      if (more) filled += 1;
      return more;
    };
    cleanups.push(() => void (DocumentFlow.prototype.step = step));
    const work = pendingWork();
    cleanups.push(() => work.restore());
    const live = mountedForOracle(docx(kind));
    cleanups.push(() => live.dispose());
    const { surface } = live;
    await settled(live, work);
    expect(surface.publishedLayout().pages.length).toBeGreaterThanOrEqual(CHAPTERS);
    expect(filled).toBeGreaterThanOrEqual(CHAPTERS);

    const { session } = surface;
    const paragraphId = session
      .paragraphIds()
      .find((id) => paragraphTextOf(session.part(), id)?.startsWith(`Text ${MIDDLE} `))!;
    const at = { paragraphId, offset: 12 };
    surface.setSelection({ anchor: at, head: at });
    const counts: Record<string, number> = {};
    // The first round can fill what only an edit asks for.
    for (const round of ['first', 'second'])
      for (const [action, act] of [
        ['Enter', () => surface.splitParagraph()],
        ['join', () => surface.deleteBackward()],
        ['key', () => surface.type('x')],
        ['Backspace', () => surface.deleteBackward()],
      ] as const) {
        filled = 0;
        act();
        await settled(live, work);
        counts[`${round} ${action}`] = filled;
      }
    console.log(name, JSON.stringify(counts));
    for (const count of Object.values(counts)) expect(count).toBeLessThanOrEqual(3);
  });
