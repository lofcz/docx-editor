// A row keeps in which rooms it could start. The kept answers have to equal the probe that places
// the row at the end of a page, in every room and in any order.

import { expect, test } from 'bun:test';
import { readOoxmlPart } from '@docx-editor.dev/core/store';
import { randomFrom } from '../../flow/__tests__/toy-story.ts';
import { story } from '../../flow/fill/__tests__/table-stories.ts';
import {
  createFixedMeasurer,
  createLayoutSession,
  createParagraphLayoutCache,
  layoutSemanticDocument,
} from '../../index.ts';
import type { SectionPrepass } from '../../section-prepass-types.ts';
import { initialCellCursors } from '../../table-cell-cursor.ts';
import { probeRowFragmentProgress } from '../../table-row-progress-probe.ts';
import { TableBoxes, tableContentOf } from '../table-boxes.ts';
import { TableRowBoxes } from '../table-row-boxes.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const geometry = { width: 260, height: 220, margin: { top: 10, right: 10, bottom: 10, left: 10 } };
const measurer = createFixedMeasurer(6, 14);
const ROOMS = 25;

function tablesOf(seed: number, compatibilityMode: number) {
  const body = story(seed, {
    ...{ merges: true, nested: true, heights: true, keeps: true },
    spacing: seed % 3 === 0,
  });
  const read = readOoxmlPart(`<w:document xmlns:w="${W}"><w:body>${body}</w:body></w:document>`, {
    name: '/word/document.xml',
    contentType: 'app/xml',
  });
  if (!read.ok) throw new Error(read.reason);
  const session = createLayoutSession();
  const cache = createParagraphLayoutCache<never>();
  layoutSemanticDocument(read.part, 1, { measurer, geometry, compatibilityMode, session, cache });
  const { prepared, contentWidth } = session.prepass as SectionPrepass;
  const boxes = new TableBoxes();
  boxes.enter(session.boxes!.tables!);
  return prepared.flatMap((entry) =>
    entry.kind === 'table' ? tableContentOf(boxes.boxOf(entry.table, contentWidth).profile) : []
  );
}

for (const compatibilityMode of [14, 15])
  test(`a row starts where its probe says so, in mode ${compatibilityMode}`, () => {
    let [asked, probed, refused] = [0, 0, 0];
    for (let seed = 1; seed <= 30; seed += 1) {
      const random = randomFrom(seed);
      for (const { structure, deps } of tablesOf(seed, compatibilityMode)) {
        const { columnWidthsPt: cols, cellSpacingPt, rows } = structure!;
        const boxes = new TableRowBoxes();
        const grid = { cols, cellSpacingPt, left: 0 };
        for (const row of rows)
          for (let turn = 0; turn < ROOMS; turn += 1) {
            const place = { ...deps, rowAtPageStart: random(4) === 0 };
            const top = 5 + random(600) / 7;
            const bottom = top + random(900) / 7;
            const probe = (breaks?: typeof deps.cache): boolean =>
              probeRowFragmentProgress(
                ...([row, cols, 0, top, bottom, false, 0, place, initialCellCursors(row)] as const),
                cellSpacingPt,
                { requireEveryCell: true, ...(breaks ? { breaks } : {}) }
              );
            const starts = boxes.startsIn(row, grid, bottom - top, place, deps, (breaks) => {
              probed += 1;
              return probe(breaks);
            });
            expect({ seed, row: row.id, room: bottom - top, starts }).toEqual({
              ...{ seed, row: row.id, room: bottom - top },
              starts: probe(),
            });
            asked += 1;
            if (!starts) refused += 1;
          }
      }
    }
    expect(refused).toBeGreaterThan(asked / 10);
    expect(probed).toBeLessThan(asked / 2);
  });
