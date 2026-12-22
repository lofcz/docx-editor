import { expect, test } from 'bun:test';
import { createFixedMeasurer, layoutSemanticDocument } from '@docx-editor.dev/core/layout';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { elevenPointDefaults } from '../../layout/__tests__/fixtures/eleven-point-defaults.ts';
import type { LineRecord } from '../../layout/semantic-records.ts';
import { DEFAULT_RUN_STYLE } from '../../layout/run-style.ts';
import { plainLineForPaint } from '../plain-line-paint.ts';

test('ordinary words share a painted range before a separately clipped space', () => {
  const read = readOoxmlPart(
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
      '<w:p><w:r><w:t>abc def hij klm nopq next</w:t></w:r></w:p>' +
      '<w:sectPr><w:pgSz w:w="2400" w:h="8000"/><w:pgMar w:left="0" w:right="0" w:top="0" w:bottom="0"/></w:sectPr>' +
      '</w:body></w:document>',
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!read.ok) throw Error(read.reason);
  const layout = layoutSemanticDocument(read.part, 0, {
    measurer: createFixedMeasurer(6, 14),
    styleCascade: elevenPointDefaults(),
  });
  const paragraph = layout.pages[0]!.fragments[0]!;
  if (paragraph.kind !== 'paragraph') throw Error('Expected a paragraph');
  const line = paragraph.lines[0]!;
  const space = line.spans.at(-1)!;
  expect(space.lineEndWhitespace).toBe(true);
  expect(space.text).toBe(' ');
  const painted = plainLineForPaint(line);
  expect(painted.spans).toHaveLength(2);
  expect(painted.spans[0]!.text).toBe('abc def hij klm nopq');
  expect(painted.spans[0]!.range.end).toBe(space.range.start);
  expect(painted.spans[1]).toBe(space);
  expect(line.spans.length).toBeGreaterThan(2);
});

test('words before the blank that ends a wrapped line share one span and keep its width', () => {
  const word = (text: string, start: number, extra = {}) => ({
    text,
    range: { paragraphId: 'p', start, end: start + text.length },
    props,
    style,
    box: { x: start * 6, y: 0, width: text.length * 6, height: 14 },
    ...extra,
  });
  const props = [] as never;
  const style = { ...DEFAULT_RUN_STYLE };
  const line = {
    id: 'l',
    range: { paragraphId: 'p', start: 0, end: 8 },
    box: { x: 0, y: 0, width: 60, height: 14 },
    spans: [word('abc ', 0), word('def ', 4, { lineEndBlankPt: 6 })],
  } as unknown as LineRecord;
  const painted = plainLineForPaint(line);
  expect(painted.spans).toHaveLength(1);
  expect(painted.spans[0]).toMatchObject({ text: 'abc def ', lineEndBlankPt: 6 });
  // A span with any other field keeps its own element.
  const early = { ...line, spans: [word('abc ', 0, { projected: true }), word('def ', 4)] };
  expect(plainLineForPaint(early as unknown as LineRecord).spans).toHaveLength(2);
});

test('Czech Latin Extended-A words share one painted span and patch in place without rebuilding DOM', () => {
  const mkLayout = (text: string) => {
    const read = readOoxmlPart(
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' +
        `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>` +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:left="1440" w:right="1440" w:top="1440" w:bottom="1440"/></w:sectPr>' +
        '</w:body></w:document>',
      { name: '/word/document.xml', contentType: 'application/xml' }
    );
    if (!read.ok) throw Error(read.reason);
    return layoutSemanticDocument(read.part, 0, {
      measurer: createFixedMeasurer(6, 14),
      styleCascade: elevenPointDefaults(),
    });
  };
  const before = mkLayout('Obsah úvodní aktivity');
  const after = mkLayout('Obsah úvodní aktivity a další');
  const pBefore = before.pages[0]!.fragments[0]!;
  const pAfter = after.pages[0]!.fragments[0]!;
  if (pBefore.kind !== 'paragraph' || pAfter.kind !== 'paragraph')
    throw Error('Expected paragraph');
  const painted = plainLineForPaint(pAfter.lines[0]!);
  expect(painted.spans).toHaveLength(1);
  expect(painted.spans[0]!.text).toBe('Obsah úvodní aktivity a další');
});
