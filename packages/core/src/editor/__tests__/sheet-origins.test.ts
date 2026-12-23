// The place of a sheet is known in one way only: from the page tree.
//
// Layout may give the corner of a page any coordinates. These tests move every page record to a
// random corner. Hit tests, carets, selection, table chrome and paint must answer as before.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { expect, test } from 'bun:test';
import { strToU8, zipSync } from 'fflate';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { pagesOf } from '../../layout/flow/view/pages-of-layout.ts';
import { mapNoteAreaBoxes } from '../../layout/note-area-boxes.ts';
import { hitTestSheet, isFurniturePoint, pageAtY } from '../../layout/semantic-hit-test.ts';
import { caretAt } from '../../layout/semantic-interaction.ts';
import type { LayoutBox, PageRecord, SemanticLayout } from '../../layout/semantic-records.ts';
import {
  findTableInteractionAt,
  pageContentToSheet,
  sheetToPageContent,
  tableInteractionIndex,
} from '../../layout/semantic-table-interaction.ts';
import { paintSemanticLayout } from '../../output/semantic-paint.ts';
import { paintSelectionOverlay } from '../../output/semantic-selection-overlay.ts';
import { bodyBlockBands } from '../surface-history-reveal.ts';
import { noteStoryHitAtSheetPoint } from '../surface-note-story.ts';
import {
  findEmptyFurnitureBandAtPagePoint,
  findNoteAtPagePoint,
  findStoryAtPagePoint,
  isBodyContentPoint,
  pagePointAt,
} from '../surface-scope.ts';
import { storyContentBox } from '../surface-story-geometry.ts';
import { findTableOnPage } from '../surface-table-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PKG = 'http://schemas.openxmlformats.org/package/2006/relationships';
const MAIN = 'application/vnd.openxmlformats-officedocument.wordprocessingml';

const text = (value: string) => `<w:r><w:t xml:space="preserve">${value}</w:t></w:r>`;
const paragraph = (value: string) => `<w:p>${text(value)}</w:p>`;
const table = (name: string) =>
  '<w:tbl><w:tblPr/><w:tblGrid><w:gridCol w:w="3000"/><w:gridCol w:w="4000"/></w:tblGrid>' +
  [1, 2]
    .map(
      (row) =>
        `<w:tr>${[1, 2].map((cell) => `<w:tc><w:tcPr/>${paragraph(`${name} ${row}${cell}`)}</w:tc>`).join('')}</w:tr>`
    )
    .join('') +
  '</w:tbl>';

/** Pages with a table in the header and in the body, a footer, footnotes and a control. */
function document(): Uint8Array {
  const body: string[] = [];
  const notes: string[] = [];
  for (let i = 0; i < 60; i += 1) {
    let runs = text(i % 3 === 1 ? `Žluťoučký kůň ${i} `.repeat(12) : `Odstavec ${i}`);
    if (i % 7 === 2) {
      const id = notes.length + 1;
      notes.push(`<w:footnote w:id="${id}">${paragraph(`Poznámka ${id} `.repeat(9))}</w:footnote>`);
      runs += `<w:r><w:footnoteReference w:id="${id}"/></w:r>`;
    }
    body.push(`<w:p>${runs}</w:p>`);
    if (i % 11 === 5) body.push(table(`T${i}`), '<w:p/>');
    if (i === 30)
      body.push(
        '<w:sdt><w:sdtPr><w:id w:val="5"/></w:sdtPr>' +
          `<w:sdtContent>${paragraph('V prvku')}</w:sdtContent></w:sdt>`
      );
  }
  const override = (name: string, type: string) =>
    `<Override PartName="/word/${name}.xml" ContentType="${MAIN}.${type}+xml"/>`;
  const relation = (id: string, type: string) =>
    `<Relationship Id="${id}" Type="${R}/${type}" Target="${type}${type === 'footnotes' ? '' : '1'}.xml"/>`;
  const mark = (type: string, id: number, element: string) =>
    `<w:footnote w:type="${type}" w:id="${id}"><w:p><w:r><w:${element}/></w:r></w:p></w:footnote>`;
  return zipSync({
    '[Content_Types].xml': strToU8(
      '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        override('document', 'document.main') +
        override('header1', 'header') +
        override('footer1', 'footer') +
        `${override('footnotes', 'footnotes')}</Types>`
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${PKG}"><Relationship Id="rId1" ` +
        `Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${PKG}">${relation('rIdH', 'header')}${relation('rIdF', 'footer')}` +
        `${relation('rIdN', 'footnotes')}</Relationships>`
    ),
    'word/header1.xml': strToU8(
      `<w:hdr xmlns:w="${W}">${table('H')}${paragraph('Záhlaví')}</w:hdr>`
    ),
    'word/footer1.xml': strToU8(`<w:ftr xmlns:w="${W}">${paragraph('Zápatí')}</w:ftr>`),
    'word/footnotes.xml': strToU8(
      `<w:footnotes xmlns:w="${W}">${mark('separator', -1, 'separator')}` +
        `${mark('continuationSeparator', 0, 'continuationSeparator')}${notes.join('')}</w:footnotes>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${body.join('')}<w:sectPr>` +
        '<w:headerReference w:type="default" r:id="rIdH"/><w:footerReference w:type="default" r:id="rIdF"/>' +
        '<w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" w:bottom="1440" ' +
        'w:left="1440" w:header="720" w:footer="720"/></w:sectPr></w:body></w:document>'
    ),
  });
}

/** A seeded random number in [0, 1). */
function randomFrom(seed: number): () => number {
  let state = seed;
  return () => {
    state = (Math.imul(state, 1664525) + 1013904223) >>> 0;
    return state / 2 ** 32;
  };
}

/** The same sheet with its corner somewhere else. */
function moved(page: PageRecord, dx: number, dy: number): PageRecord {
  const place = ({ x, y, ...size }: LayoutBox): LayoutBox => ({ x: x + dx, y: y + dy, ...size });
  const { header, footer, footnotes, endnotes } = page;
  return {
    ...page,
    box: place(page.box),
    contentBox: place(page.contentBox),
    ...(header ? { header: { ...header, box: place(header.box) } } : {}),
    ...(footer ? { footer: { ...footer, box: place(footer.box) } } : {}),
    ...(footnotes ? { footnotes: mapNoteAreaBoxes(footnotes, place) } : {}),
    ...(endnotes ? { endnotes: mapNoteAreaBoxes(endnotes, place) } : {}),
  };
}

function open(): SemanticLayout {
  const mounted = mountPaginatedSurface(globalThis.document.createElement('div'), document(), {
    scale: 1,
  });
  if (!mounted.ok) throw new Error(mounted.reason);
  const layout = mounted.surface.layout();
  mounted.surface.destroy();
  return layout;
}

/** An answer without the rounding of a moved box. */
const answer = (value: unknown): string =>
  JSON.stringify(value, (_key, field) =>
    typeof field === 'number' ? Math.round(field * 1e4) / 1e4 + 0 : field
  );

const layout = open();
const layouts = [1, 2, 3].map((seed): SemanticLayout => {
  const random = randomFrom(seed);
  const corner = () => Math.round((random() - 0.5) * 80_000) / 4;
  return { ...layout, pages: layout.pages.map((page) => moved(page, corner(), corner())) };
});

function sameAnswers(ask: (layout: SemanticLayout) => unknown): void {
  const expected = answer(ask(layout));
  for (const other of layouts) expect(answer(ask(other))).toBe(expected);
}

/** Points all over the stack: margins, bands, text, notes, gaps and past both ends. */
const points: { x: number; y: number }[] = [];
{
  const random = randomFrom(9);
  const last = layout.pages.at(-1)!.box;
  for (let i = 0; i < 600; i += 1)
    points.push({
      x: random() * (last.width + 60) - 30,
      y: random() * (last.y + last.height + 80) - 40,
    });
}
const centered = (index: number): number => (index % 2) * 7;

test('the document has every kind of story', () => {
  expect(layout.pages.length).toBeGreaterThan(3);
  expect(layout.pages.every(({ header, footer }) => header && footer)).toBe(true);
  expect(layout.pages.some(({ footnotes }) => footnotes?.notes.length)).toBe(true);
  expect(layout.contentControls?.length).toBe(1);
  expect(layouts[0]!.pages[2]!.box.y).not.toBe(layout.pages[2]!.box.y);
});

test('a point on the stack means the same place', () => {
  sameAnswers((asked) => points.map(({ y }) => pageAtY(asked, y)));
  sameAnswers((asked) => points.map((point) => isFurniturePoint(asked, point)));
  sameAnswers((asked) => points.map((point) => hitTestSheet(asked, point)));
  sameAnswers((asked) => points.map(({ x, y }) => sheetToPageContent(asked, x, y, centered)));
  sameAnswers((asked) => points.map((point) => isBodyContentPoint(asked, point, centered)));
  sameAnswers((asked) =>
    points.map((point) => {
      const at = pagePointAt(asked, point, centered);
      const [note, story] = [findNoteAtPagePoint(at), findStoryAtPagePoint(at)];
      return [
        at?.page.index,
        at?.contentOrigin,
        note && [note.scopeId, note.local],
        story && [story.kind, story.pageIndex, story.local],
        findEmptyFurnitureBandAtPagePoint(at),
      ];
    })
  );
});

test('a drag through the notes stays in the nearest note', () => {
  const scopeId = layout.pages.flatMap(({ footnotes }) => footnotes?.notes ?? [])[0]!.scopeId;
  sameAnswers((asked) =>
    points.map((point) => {
      const hit = noteStoryHitAtSheetPoint(asked, point, centered, scopeId);
      return hit && [hit.pageIndex, hit.scopeId, hit.local];
    })
  );
});

test('carets, story boxes and block bands keep their places', () => {
  const ids = [
    ...new Set(
      layout.pages.flatMap(({ fragments, footnotes }) =>
        [...fragments, ...(footnotes?.notes.flatMap((note) => note.fragments) ?? [])].flatMap(
          (fragment) => (fragment.kind === 'paragraph' ? [fragment.paragraphId] : [])
        )
      )
    ),
  ];
  sameAnswers((asked) => ids.map((paragraphId) => caretAt(asked, { paragraphId, offset: 0 })));
  sameAnswers((asked) => ids.map((id) => bodyBlockBands(asked, id)));
  sameAnswers((asked) =>
    ids.map((paragraphId) => {
      const caret = caretAt(asked, { paragraphId, offset: 0 });
      return caret && storyContentBox(pagesOf(asked).page(caret.pageIndex)!, paragraphId);
    })
  );
});

test('table chrome stands on its table', () => {
  sameAnswers((asked) =>
    tableInteractionIndex(asked).occurrences.map((occurrence) => [
      occurrence.pageIndex,
      occurrence.pageContentBox,
      findTableOnPage(asked, occurrence.table.tableId, occurrence.pageIndex)?.origin,
      pageContentToSheet(occurrence.pageIndex, 3, 4, asked),
    ])
  );
  sameAnswers((asked) =>
    points.map(({ x, y }) => findTableInteractionAt(tableInteractionIndex(asked), x, y, asked))
  );
});

test('paint and the selection overlay are the same', () => {
  const html = (asked: SemanticLayout) => {
    const host = globalThis.document.createElement('div');
    paintSemanticLayout(host, asked, { scale: 1.5 });
    const layer = globalThis.document.createElement('div');
    const rects = asked.pages.map(({ index }) => ({
      pageIndex: index,
      x: 5,
      y: 6,
      width: 70,
      height: 8,
    }));
    paintSelectionOverlay(layer, asked, rects, { scale: 1.5 });
    return [host.innerHTML, layer.innerHTML];
  };
  const expected = html(layout);
  expect(expected[1]).toContain('px');
  for (const other of layouts) expect(html(other)).toEqual(expected);
});
