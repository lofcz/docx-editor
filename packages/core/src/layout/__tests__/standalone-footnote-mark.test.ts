import { expect, test } from 'bun:test';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../store/package/note-properties.ts';
import { readOoxmlPart, serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  layoutSemanticDocument,
} from '../semantic-layout.ts';
import { linesOf, type ParagraphFragmentRecord } from '../semantic-records.ts';
import { loadBody } from './float-over-table-harness.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const measurer = createFixedMeasurer(5, 12);

function withNote(id: number, numStart: number, numFmt: 'decimal' | 'lowerRoman') {
  const result = readOoxmlPart(
    `<w:footnotes xmlns:w="${W}"><w:footnote w:id="${id}"><w:p><w:r><w:footnoteRef/><w:t>Label</w:t></w:r></w:p></w:footnote></w:footnotes>`,
    { name: '/word/footnotes.xml', contentType: 'app/xml' }
  );
  if (!result.ok) throw new Error(result.reason);
  const footnotes = { ...resolveFootnoteProperties(undefined, undefined), numStart, numFmt };
  const endnotes = resolveEndnoteProperties(undefined, undefined);
  return {
    footnotesPart: result.part,
    endnotesPart: null,
    documentFootnoteProps: footnotes,
    footnotePropsBySection: [footnotes],
    documentEndnoteProps: endnotes,
    endnotePropsBySection: [endnotes],
    measurer,
    producer: 'standalone-footnote-mark',
  } as NotesLayoutInput;
}

test('a standalone footnote mark holds one text position and has no link', () => {
  const part = loadBody(
    '<w:p><w:r><w:footnoteRef/><w:t>Label</w:t><w:footnoteReference w:id="7"/></w:r></w:p>'
  );
  const xml = serializeOoxmlPart(part);
  const options = { measurer, session: createLayoutSession() };
  const spans = linesOf(layoutSemanticDocument(part, 0, options))[0]!.spans;
  expect(spans.map((span) => span.text)).toEqual(['1', 'Label']);
  expect(spans[0]!.projected).toBe(true);
  expect(spans[0]!.noteNav).toBeUndefined();
  expect(spans[0]!.range).toMatchObject({ start: 0, end: 1 });
  expect(spans[0]!.box.width).toBeGreaterThan(0);
  expect(spans[1]!.box.x).toBeCloseTo(spans[0]!.box.x + spans[0]!.box.width, 5);

  const body = layoutSemanticDocument(part, 1, { ...options, notes: withNote(7, 12, 'decimal') });
  const marked = linesOf(body)[0]!.spans;
  expect(marked.map((span) => span.text)).toEqual(['1', 'Label', '12']);
  expect(marked[0]!.noteNav).toBeUndefined();
  expect(marked[2]!.noteNav?.direction).toBe('to-note');
  expect(serializeOoxmlPart(part)).toBe(xml);
});

test('the enclosing footnote still controls suppression and numbering', () => {
  for (const mark of [null, 'iv']) {
    const own = mark ? '' : ' w:customMarkFollows="1"';
    const part = loadBody(`<w:p><w:r><w:footnoteReference w:id="3"${own}/></w:r></w:p>`);
    const { pages } = layoutSemanticDocument(part, 0, {
      measurer,
      notes: withNote(3, 4, 'lowerRoman'),
    });
    const [paragraph] = pages[0]!.footnotes!.notes[0]!.fragments;
    const { spans } = (paragraph as ParagraphFragmentRecord).lines[0]!;
    expect(spans.map((span) => span.text)).toEqual(mark ? [mark, 'Label'] : ['Label']);
    expect(spans[0]!.noteNav?.direction).toBe(mark ? 'to-body' : undefined);
  }
});
