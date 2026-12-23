// An edited document, once settled, is laid out as if it had just been opened.
//
// Seeded editing sessions run on documents where an edit reaches beyond its paragraph: chains of
// `w:keepNext` (CT_OnOff, ECMA-376 Part 1, 17.3.1.15), footnotes (`w:footnoteReference`,
// CT_FtnEdnRef, 17.11.14), sections (`w:sectPr`, CT_SectPr, 17.6.18), and tables that split across
// pages (`w:tbl`, CT_Tbl, 17.4.37). See `settled-layout-oracle-fixture.ts`.

import { runLayoutOracle, randomNumbers } from './settled-layout-oracle-fixture.ts';
import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import {
  createFootnoteDocx,
  sectPr,
  SENTENCE,
} from '../../export/__tests__/footnote-export-docx-fixture.ts';

// Every compared step opens the document again and lays it out from the top.
setDefaultTimeout(600_000);

interface Shape {
  readonly paragraphs: number;
  readonly notes?: number;
  readonly keeps?: number;
  readonly sections?: boolean;
  readonly tables?: boolean;
}

function documentOf(shape: Shape, seed: number): Uint8Array {
  const random = randomNumbers(seed);
  const docx = createFootnoteDocx();
  const body: string[] = [];
  const sentences = (most: number) => SENTENCE.repeat(1 + Math.floor(random() * most));
  for (let index = 0; index < shape.paragraphs; index += 1) {
    const after = random() < (shape.notes ?? 0) ? docx.noteReference(1 + (index % 4)) : '';
    const keep = random() < (shape.keeps ?? 0) ? '<w:keepNext/>' : '';
    const section =
      shape.sections && index % 12 === 11
        ? sectPr({ type: index % 24 === 11 ? 'continuous' : 'nextPage' })
        : '';
    body.push(docx.paragraph(sentences(4), { after, pPr: keep + section }));
    if (!shape.tables || index % 9 !== 4) continue;
    const cell = (text: string) =>
      `<w:tc><w:tcPr><w:tcW w:w="4500" w:type="dxa"/></w:tcPr>${docx.paragraph(text)}</w:tc>`;
    const rows = Array.from(
      { length: 6 },
      (_, row) =>
        `<w:tr>${row === 0 ? '<w:trPr><w:tblHeader/></w:trPr>' : ''}${cell(`Term ${row}`)}${cell(sentences(3))}</w:tr>`
    );
    body.push(
      '<w:tbl><w:tblPr><w:tblW w:w="9000" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>' +
        `<w:tblGrid><w:gridCol w:w="4500"/><w:gridCol w:w="4500"/></w:tblGrid>${rows.join('')}</w:tbl>`
    );
  }
  return docx.bytes(body.join(''));
}

const SHAPES: Readonly<Record<string, Shape>> = {
  'plain text': { paragraphs: 60 },
  'keep chains': { paragraphs: 60, keeps: 0.4 },
  footnotes: { paragraphs: 60, notes: 0.25 },
  sections: { paragraphs: 60, sections: true, keeps: 0.1 },
  tables: { paragraphs: 40, tables: true },
  'everything together': {
    paragraphs: 60,
    notes: 0.15,
    keeps: 0.2,
    sections: true,
    tables: true,
  },
};

describe('a settled layout equals a layout made from nothing', () => {
  for (const [name, shape] of Object.entries(SHAPES))
    for (const seed of [1, 2])
      test(`${name}, seed ${seed}`, async () => {
        const report = await runLayoutOracle(documentOf(shape, seed), {
          seed,
          steps: 24,
          compareEvery: 6,
        });
        expect(report.failure).toBeNull();
        // The session did edit, over several pages, and some sheets were compared as painted.
        expect(report.edits).toBeGreaterThan(12);
        expect(report.pages).toBeGreaterThan(3);
        expect(report.painted).toBeGreaterThan(0);
      });
});
