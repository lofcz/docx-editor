// Whether a table's header and first row start on the page is asked again whenever the text above
// moves the table. The rows are the same, so their lines are broken for the first question only.

import { expect, test } from 'bun:test';
import { readOoxmlPart, type OoxmlElement, type OoxmlPart } from '@docx-editor.dev/core/store';
import { createFixedMeasurer, createLayoutSession, layoutSemanticDocument } from '../index.ts';
import { createParagraphLayoutCache } from '../layout-cache.ts';
import { measuredParagraphTestRecorder } from '../paragraph-break-request.ts';
import type { PendingLine } from '../pending-line.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const p = (text: string, after = 0) =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="${after}"/></w:pPr><w:r><w:t>${text}</w:t></w:r></w:p>`;
const row = (text: string, header = false) =>
  `<w:tr>${header ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}<w:tc>${p(text)}</w:tc></w:tr>`;
const SPACES = [0, 20, 40, 60, 10, 30, 50];

test('a table that does not start on its page breaks the lines of its first row once', () => {
  const words = Array.from({ length: 60 }, (_, at) => `word${at}`).join(' ');
  const read = readOoxmlPart(
    `<w:document xmlns:w="${W}"><w:body>` +
      Array.from({ length: 14 }, (_, at) => p(`line ${at}`)).join('') +
      SPACES.map((after) => p('above', after)).join('') +
      `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid>${row('Head', true)}${row(words)}</w:tbl>` +
      '<w:sectPr><w:pgSz w:w="8000" w:h="6000"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
      '</w:body></w:document>',
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  const { part } = read;
  const body = part.root.children[0] as OoxmlElement;
  const cache = createParagraphLayoutCache<readonly PendingLine[]>({ retainAcrossPasses: true });
  const session = createLayoutSession();
  const measurer = createFixedMeasurer(6, 14);
  /** The document with one of the paragraphs above the table, each with another space below. */
  const pages = (above: number) => {
    const children = body.children.filter((_, at) => at < 14 || at >= 21 || at === 14 + above);
    const version = { ...part, root: { ...part.root, children: [{ ...body, children }] } };
    const options = { measurer, cache, session, compatibilityMode: 15 };
    return layoutSemanticDocument(version as OoxmlPart, 1, options).pages;
  };
  const kinds = (page: ReturnType<typeof pages>[number]) => page.fragments.map(({ kind }) => kind);
  const recorder = measuredParagraphTestRecorder();
  try {
    SPACES.forEach((_, above) => {
      // A sweep takes lines that no key names. A placed row keeps its height, not its lines.
      cache.clear();
      const [first, second] = pages(above);
      expect(kinds(first!)).not.toContain('table');
      expect(kinds(second!)[0]).toBe('table');
    });
  } finally {
    recorder.dispose();
  }
  const cell = recorder.paragraphIds.filter((id) => id.startsWith(body.children[21]!.id));
  const counts = new Map<string, number>();
  for (const id of cell) counts.set(id, (counts.get(id) ?? 0) + 1);
  expect(counts.size).toBeGreaterThan(0);
  // Once for the question whether it starts, once for its place.
  expect(Math.max(...counts.values())).toBeLessThanOrEqual(2);
});
