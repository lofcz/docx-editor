// Text, tables and their keep rules in the page flow, fresh and after edits.

import { expect, setDefaultTimeout, test } from 'bun:test';
import { readOoxmlPart, type OoxmlPart } from '@docx-editor.dev/core/store';
import { applyTreeOp } from '../../../store/store/tree-ops.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
  type SemanticLayout,
} from '../../index.ts';
import { flowRoutes } from '../legacy-routes.ts';
import { pageOutline } from './page-outline.ts';
import { storedPages } from './stored-pages.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

const stored = storedPages(import.meta.dir, 'section-flow');

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = {
  width: 260,
  height: 220,
  margin: { top: 10, right: 10, bottom: 10, left: 10 },
};
const measurer = createFixedMeasurer(6, 14);

function load(body: string): OoxmlPart {
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  return read.part;
}

const BOX =
  '<w:top w:val="single" w:sz="8" w:space="4"/><w:bottom w:val="single" w:sz="12" w:space="2"/>';
type Random = ReturnType<typeof randomFrom>;

function paragraph(random: Random): string {
  const share = (percent: number): boolean => random(100) < percent;
  const run = (text: string) => `<w:r><w:t xml:space="preserve">${text}</w:t></w:r>`;
  const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  const properties = [
    share(20) ? '<w:keepNext/>' : '',
    share(10) ? '<w:keepLines/>' : '',
    share(5) ? '<w:pageBreakBefore/>' : '',
    share(20) ? `<w:pBdr>${BOX}</w:pBdr>` : '',
    share(20) ? '<w:shd w:val="clear" w:fill="DDEEFF"/>' : '',
    `<w:spacing w:before="${random(4) * 60}" w:after="${random(4) * 80}"/>`,
    share(15) ? '<w:contextualSpacing/>' : '',
    share(20) ? '<w:jc w:val="center"/>' : '',
  ].join('');
  const text = share(8)
    ? ''
    : (share(6) ? pageBreak : '') +
      run('words of text '.repeat(1 + random(share(10) ? 60 : 12))) +
      (share(6) ? pageBreak + run('after it') : '');
  return `<w:p><w:pPr>${properties}</w:pPr>${text}</w:p>`;
}

function table(random: Random): string {
  const cell = () =>
    `<w:tc><w:tcPr><w:tcW w:w="2300" w:type="dxa"/></w:tcPr>${paragraph(random)}</w:tc>`;
  const row = (at: number) =>
    `<w:tr>${at === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cell()}${cell()}</w:tr>`;
  const rows = Array.from({ length: 1 + random(6) }, (_, at) => row(at)).join('');
  return (
    '<w:tbl><w:tblPr><w:tblLayout w:type="fixed"/></w:tblPr><w:tblGrid><w:gridCol w:w="2300"/>' +
    `<w:gridCol w:w="2300"/></w:tblGrid>${rows}</w:tbl>`
  );
}

const story = (random: Random): string =>
  Array.from({ length: 4 + random(26) }, () =>
    random(8) === 0 ? table(random) : paragraph(random)
  ).join('') + paragraph(random);

const lay = (part: OoxmlPart, options: object = {}): SemanticLayout =>
  layoutSemanticDocument(part, 1, { measurer, geometry, compatibilityMode: 15, ...options });

/**
 * The records without what names a pass. The parts of a split cell and a repeated header row have
 * other names, because a page does not count the pages before it.
 */
const shown = ({ pages }: SemanticLayout): unknown =>
  JSON.parse(
    JSON.stringify(pages, (key, value: unknown) =>
      key === 'pageFieldSource' || key === 'hasBodyPageFields'
        ? undefined
        : key === 'fragmentIndex'
          ? Number(value) > 0
          : typeof value === 'number'
            ? Math.round(value * 1000) / 1000
            : key === 'id' && typeof value === 'string'
              ? value
                  .replace(/:occ:.*$/s, ':occ')
                  .replace(/^(line:.*):\d+(:\d+(?::occ)?)$/, '$1$2')
                  .replace(/#f[1-9]\d*$/, '#f+')
              : value
    )
  );

test('fresh pages stand where they stood', () => {
  flowRoutes.clear();
  for (let seed = 1; seed <= 30; seed += 1) {
    const part = load(story(randomFrom(seed)));
    for (const compatibilityMode of [15, 12])
      stored.expect(`${seed}/${compatibilityMode}`, pageOutline(lay(part, { compatibilityMode })));
  }
  expect([...flowRoutes]).toEqual([['flow', 60]]);
});

function edit(part: OoxmlPart, random: Random): OoxmlPart {
  const body = part.root.children[0]!;
  if (body.kind === 'textValue') throw new Error('no body');
  const paragraphs = body.children.filter((child) => child.kind === 'paragraph');
  const at = random(paragraphs.length);
  const { id } = paragraphs[at]!;
  const text = random(3) ? 'x' : 'many words '.repeat(9);
  const ops: Parameters<typeof applyTreeOp>[1][] = [
    { op: 'insertText', paragraphId: id, offset: 0, text },
    { op: 'splitParagraph', paragraphId: id, offset: 0 },
    { op: 'joinParagraphs', firstId: id, secondId: paragraphs[at + 1]?.id ?? id },
  ];
  const result = applyTreeOp(part, ops[random(ops.length)]!);
  return result.ok ? result.part : part;
}

test('pages after edits equal fresh pages, and untouched ones stay the same objects', () => {
  let kept = 0;
  let edits = 0;
  for (let seed = 1; seed <= 20; seed += 1) {
    const random = randomFrom(seed);
    const session = createLayoutSession();
    const cache = createParagraphLayoutCache<never>({ maxEntries: 500 });
    let part = load(story(random));
    let before = lay(part, { session, cache });
    for (let step = 0; step < 12; step += 1) {
      const next = edit(part, random);
      if (next === part) continue;
      part = next;
      edits += 1;
      const after = lay(part, { session, cache });
      expect({ seed, step, pages: shown(after) }).toEqual({ seed, step, pages: shown(lay(part)) });
      kept += after.pages.filter((page) => before.pages.includes(page)).length;
      before = after;
    }
  }
  expect(edits).toBeGreaterThan(100);
  expect(kept).toBeGreaterThan(edits);
});
