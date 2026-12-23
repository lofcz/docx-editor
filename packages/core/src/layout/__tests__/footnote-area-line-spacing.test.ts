// Auto line spacing below a line's text may cross the bottom margin of a plain page, but
// not into a footnote area.

import { describe, expect, test } from 'bun:test';
import { zipSync, strToU8 } from 'fflate';
import type { PageRecord } from '../semantic-records.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { resolveNotesPart } from '../../store/package/note-references.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../store/package/note-properties.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { createLayoutSession } from '../layout-session.ts';
import { layoutSemanticDocument } from '../semantic-layout.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
/** Page height; the note area is a 12pt separator plus one 12pt note line. */
const PAGE = 200;
const AREA_TOP = PAGE - 24;
const LINE = 12;

const exact = (text: string, height = LINE) =>
  `<w:p><w:pPr><w:spacing w:before="0" w:after="0" w:line="${height * 20}" w:lineRule="exact"/></w:pPr><w:r>${text}</w:r></w:p>`;
/** A double-spaced paragraph without widow control, one line per entry. */
const double = (lines: readonly string[]) =>
  `<w:p><w:pPr><w:widowControl w:val="0"/><w:spacing w:before="0" w:after="0" w:line="480" w:lineRule="auto"/></w:pPr>${lines
    .map((line, index) => `<w:r>${index ? '<w:br/>' : ''}${line}</w:r>`)
    .join('')}</w:p>`;
const REF = '<w:footnoteReference w:id="1"/>';

function layout(body: string, compatibilityMode = 15) {
  const entries = {
    '[Content_Types].xml': `<Types xmlns="${CT}"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/><Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>`,
    '_rels/.rels': `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`,
    'word/_rels/document.xml.rels': `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`,
    'word/document.xml': `<w:document xmlns:w="${W}"><w:body>${body}<w:sectPr><w:pgSz w:w="4000" w:h="${PAGE * 20}"/><w:pgMar w:top="0" w:right="0" w:bottom="0" w:left="0"/></w:sectPr></w:body></w:document>`,
    'word/footnotes.xml': `<w:footnotes xmlns:w="${W}"><w:footnote w:type="separator" w:id="-1">${exact('<w:separator/>')}</w:footnote><w:footnote w:type="continuationSeparator" w:id="0">${exact('<w:continuationSeparator/>')}</w:footnote><w:footnote w:id="1">${exact('<w:t>Note</w:t>')}</w:footnote></w:footnotes>`,
  };
  const bytes = zipSync(
    Object.fromEntries(Object.entries(entries).map(([k, v]) => [k, strToU8(v)]))
  );
  const loaded = readOoxmlPackage(bytes);
  if (!loaded.ok) throw Error(loaded.reason);
  const part = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
  const fn = resolveFootnoteProperties(undefined, undefined);
  const en = resolveEndnoteProperties(undefined, undefined);
  const measurer = createFixedMeasurer(5, LINE);
  return layoutSemanticDocument(part, 1, {
    measurer,
    compatibilityMode,
    session: createLayoutSession(),
    notes: {
      footnotesPart: resolveNotesPart(loaded.package, 'footnote'),
      endnotesPart: null,
      documentFootnoteProps: fn,
      footnotePropsBySection: [fn],
      documentEndnoteProps: en,
      endnotePropsBySection: [en],
      measurer,
      compatibilityMode,
      producer: 'footnote-area-line-spacing-test',
    },
  }).pages;
}

const pageOf = (pages: readonly PageRecord[], text: string): number =>
  pages.findIndex((page) =>
    page.fragments.some(
      (fragment) =>
        fragment.kind === 'paragraph' &&
        fragment.lines.some((line) => line.spans.some((span) => span.text.includes(text)))
    )
  );

describe('line spacing above a footnote area', () => {
  /**
   * A cited opening line, a spacer, then a double-spaced paragraph whose second line box
   * ends `cross` points below the top of the note area (or of the bottom margin without
   * a citation). The glyph band of that line always fits.
   */
  /** The double-spaced line height, read off a layout where everything fits. */
  const doubled = (() => {
    const pages = layout(double(['<w:t>Probe</w:t>']));
    const first = pages[0]!.fragments[0]!;
    if (first.kind !== 'paragraph') throw new Error('expected a paragraph');
    const line = first.lines[0]!;
    // The spacing below the text is what the fit may drop; the test needs it to be real.
    expect(line.trailingSpacing ?? 0).toBeGreaterThan(2);
    return line.box.height;
  })();

  function secondLinePage(cross: number, cites = true, lines = 3, mode = 15): number {
    const spacer = AREA_TOP + cross - 2 * doubled - LINE - (cites ? 0 : AREA_TOP - PAGE);
    const words = ['<w:t>First</w:t>', '<w:t>Second</w:t>', '<w:t>Third</w:t>'].slice(0, lines);
    return pageOf(
      layout(
        exact(`<w:t>Opening</w:t>${cites ? REF : ''}`) +
          exact('<w:t>Spacer</w:t>', spacer) +
          double(words),
        mode
      ),
      'Second'
    );
  }

  test('a line whose spacing below its text crosses the note area moves on', () => {
    expect(secondLinePage(2)).toBe(1);
    expect(secondLinePage(0.5)).toBe(1);
    expect(secondLinePage(0)).toBe(0);
  });

  test('the rule holds for the closing line of a paragraph too', () => {
    expect(secondLinePage(2, true, 2)).toBe(1);
    expect(secondLinePage(0, true, 2)).toBe(0);
  });

  test('legacy modes let the spacing cross the note area as it crosses a bottom margin', () => {
    expect(secondLinePage(2, true, 3, 14)).toBe(0);
    expect(secondLinePage(2, true, 2, 14)).toBe(0);
    expect(secondLinePage(2, true, 3, 12)).toBe(0);
  });

  test('the same spacing may still cross the bottom margin of a page without notes', () => {
    expect(secondLinePage(2, false)).toBe(0);
  });
});
