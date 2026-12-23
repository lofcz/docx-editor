// Every text of the document stands on the pages, once, after every edit.
//
// A part of a story can come back empty from the filler: a table that moves on, a row that waits for
// its note, a float that leaves with its anchor. It has to come again on a later page. Comparing
// with a layout from nothing does not find a part that both lose, so this compares with the store.

import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import {
  paragraphTextOf,
  TreeDocumentStore,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '@docx-editor.dev/core/store';
import { layoutContext } from '../../__tests__/anchored-drawing-test-fixtures.ts';
import { createLayoutSession, layoutSemanticDocument, type SemanticLayout } from '../../index.ts';
import type { SemanticLayoutOptions } from '../../semantic-layout-options.ts';
import type { BlockFragmentRecord } from '../../semantic-records.ts';
import { story } from '../fill/__tests__/table-stories.ts';
import {
  columnDocument,
  randomStory as columnStory,
} from '../fill/columns/__tests__/column-stories.ts';
import { CELL_STORIES, cellStory } from '../fill/floats/__tests__/cell-stories.ts';
import {
  pictureDocument,
  randomStory as floatStory,
} from '../fill/floats/__tests__/float-stories.ts';
import {
  document as frameDocument,
  randomBody as frameBody,
} from '../fill/floats/__tests__/frame-stories.ts';
import {
  documentWithNotes,
  randomBody as tableBody,
} from '../fill/floats/__tests__/positioned-stories.ts';
import { randomFrom } from './toy-story.ts';

setDefaultTimeout(120_000);

const STEPS = 14;

interface Made {
  readonly part: OoxmlPart;
  readonly options: SemanticLayoutOptions;
}

const STORIES: readonly (readonly [string, number, (seed: number, mode: number) => Made])[] = [
  [
    'tables with merges, heights and keeps',
    24,
    (seed, mode) =>
      pictureDocument(
        story(seed, { merges: true, heights: true, keeps: true, nested: true, breaks: true }),
        mode
      ),
  ],
  [
    'pictures in cells',
    24,
    (seed, mode) => {
      const [, cells] = CELL_STORIES[(seed * 7) % CELL_STORIES.length]!;
      const body = cellStory(cells);
      const outside = seed % 2 === 0;
      return pictureDocument(
        outside ? body.replaceAll('layoutInCell="1"', 'layoutInCell="0"') : body,
        mode
      );
    },
  ],
  [
    'positioned tables with notes and pictures',
    24,
    (seed, mode) =>
      documentWithNotes(
        tableBody(seed, {
          from: 'both',
          tall: seed % 2 === 0,
          raised: seed % 3 === 0,
          pairs: true,
          tables: true,
          notes: true,
          pictures: seed % 4 === 0,
        }),
        seed,
        mode
      ),
  ],
  [
    'frames and drop caps beside tables',
    16,
    (seed, mode) =>
      frameDocument(
        frameBody(seed, { from: 'both', caps: true, tables: true, pictures: 'cells' }),
        mode
      ),
  ],
  [
    'pictures in the text',
    16,
    (seed, mode) => pictureDocument(floatStory(seed, ['after', 'back', 'fixed']), mode),
  ],
  [
    'sections with columns',
    16,
    (seed, mode) => columnDocument(columnStory(seed, { emptyMarks: seed % 2 === 0 }), mode),
  ],
];

const childrenOf = (node: OoxmlNode): readonly OoxmlNode[] =>
  node.kind === 'textValue' ? [] : node.children;
const named = (node: OoxmlNode, name: string): OoxmlElement | undefined =>
  childrenOf(node).find(
    (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === name
  );
const attribute = (node: OoxmlElement | undefined, name: string): string | undefined =>
  node?.attributes.find(({ localName }) => localName === name)?.value;

interface Site {
  readonly id: string;
  readonly parent: string;
  readonly at: number;
  readonly length: number;
  /** The paragraph that ends a section keeps its place. */
  readonly closes: boolean;
}

/**
 * The paragraphs that the pages have to show. A cell that goes on with a merge shows none. A row of
 * exact height clips its text, and so does a merge whose last row has one: only that row grows.
 */
function shownParagraphs(part: OoxmlPart): readonly Site[] {
  const sites: Site[] = [];
  const visit = (parent: OoxmlElement): void => {
    for (const [at, node] of parent.children.entries()) {
      if (node.kind === 'textValue') continue;
      if (node.localName === 'p') {
        const properties = named(node, 'pPr');
        const length = paragraphTextOf(part, node.id)?.length ?? 0;
        const closes = !!properties && !!named(properties, 'sectPr');
        sites.push({ id: node.id, parent: parent.id, at, length, closes });
      } else if (node.localName === 'tbl') visitTable(node);
      else if (node.localName !== 'sectPr') visit(node);
    }
  };
  const visitTable = (table: OoxmlElement): void => {
    const rows = table.children.filter(
      (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === 'tr'
    );
    const clips = (row: OoxmlElement): boolean => {
      const properties = named(row, 'trPr');
      return attribute(properties && named(properties, 'trHeight'), 'hRule') === 'exact';
    };
    const cellsOf = (row: OoxmlElement): readonly OoxmlElement[] =>
      row.children.filter(
        (child): child is OoxmlElement => child.kind !== 'textValue' && child.localName === 'tc'
      );
    const mergeOf = (cell: OoxmlElement | undefined): 'starts' | 'goes on' | null => {
      const properties = cell && named(cell, 'tcPr');
      const merge = properties && named(properties, 'vMerge');
      if (!merge) return null;
      return attribute(merge, 'val') === 'restart' ? 'starts' : 'goes on';
    };
    for (const [at, row] of rows.entries())
      for (const [column, cell] of cellsOf(row).entries()) {
        const merge = mergeOf(cell);
        if (merge === 'goes on' && at > 0) continue;
        let last = at;
        while (merge && last + 1 < rows.length) {
          if (mergeOf(cellsOf(rows[last + 1]!)[column]) !== 'goes on') break;
          last += 1;
        }
        if (!clips(rows[last]!)) visit(cell);
      }
  };
  visit(named(part.root, 'body')!);
  return sites;
}

/** The parts of each paragraph that the pages show. A repeated header row shows no new text. */
function partsOnPages({ pages }: SemanticLayout): ReadonlyMap<string, readonly [number, number][]> {
  const parts = new Map<string, [number, number][]>();
  const read = (blocks: readonly BlockFragmentRecord[]): void => {
    for (const block of blocks) {
      if (block.kind === 'table') {
        for (const row of block.rows)
          if (!row.isHeaderRepeat) for (const cell of row.cells) read(cell.blocks);
        continue;
      }
      for (const { range } of block.lines) {
        const own = parts.get(range.paragraphId) ?? [];
        parts.set(range.paragraphId, [...own, [range.start, range.end]]);
      }
    }
  };
  for (const { fragments } of pages) read(fragments);
  return parts;
}

/** What the pages miss or show twice, in words; null when they show every text once. */
function faultOf(part: OoxmlPart, layout: SemanticLayout): string | null {
  const parts = partsOnPages(layout);
  for (const { id, length } of shownParagraphs(part)) {
    if (length === 0) continue;
    const own = [...(parts.get(id) ?? [])].sort((a, b) => a[0] - b[0] || a[1] - b[1]);
    let end = 0;
    for (const [from, to] of own) {
      if (from > end) return `${id} misses ${end} to ${from} of ${length}`;
      if (from < end) return `${id} shows ${from} to ${Math.min(end, to)} twice`;
      end = to;
    }
    if (end < length) return `${id} misses ${end} to ${length} of ${length}`;
  }
  return null;
}

/** One edit of a person. Answers what it was, or null when the store refused it. */
function edit(store: TreeDocumentStore, random: (below: number) => number): string | null {
  const sites = shownParagraphs(store.part);
  const site = sites[random(sites.length)]!;
  const { id: paragraphId, length } = site;
  const way = random(10);
  if (way >= 8) {
    const moved = way === 8 ? store.undo() : store.redo();
    return moved ? (way === 8 ? 'undo' : 'redo') : null;
  }
  const offset = random(length + 1);
  const next = sites.find(({ parent, at }) => parent === site.parent && at === site.at + 1);
  const op =
    way < 3
      ? ({
          op: 'insertText',
          paragraphId,
          offset,
          text: 'more words '.repeat(1 + random(12)),
        } as const)
      : way < 5 && length > 1
        ? ({ op: 'deleteText', paragraphId, start: random(length), end: length } as const)
        : way === 5 && next && !site.closes && !next.closes
          ? ({ op: 'joinParagraphs', firstId: paragraphId, secondId: next.id } as const)
          : ({ op: 'splitParagraph', paragraphId, offset } as const);
  return store.transact((change) => void change.apply(op)).ok ? JSON.stringify(op) : null;
}

describe('every text stands on the pages once, after every edit', () => {
  for (const [name, seeds, make] of STORIES)
    test(name, () => {
      let edits = 0;
      for (let seed = 1; seed <= seeds; seed += 1)
        for (const mode of [15, 14]) {
          const { part, options } = make(seed, mode);
          const store = new TreeDocumentStore(part);
          const session = createLayoutSession();
          const random = randomFrom(seed * 31 + mode);
          const steps: string[] = [];
          for (let step = 0; step <= STEPS; step += 1) {
            const done = step === 0 ? 'open' : edit(store, random);
            if (!done) continue;
            steps.push(done);
            if (step > 0) edits += 1;
            const inlineDrawingLayout = options.inlineDrawingLayout && layoutContext(store.part);
            const laidOut = (kept?: typeof session): SemanticLayout =>
              layoutSemanticDocument(store.part, step + 1, {
                ...options,
                ...(inlineDrawingLayout ? { inlineDrawingLayout } : {}),
                ...(kept ? { session: kept } : {}),
              });
            const fault = faultOf(store.part, laidOut(session));
            if (fault) {
              const fresh = faultOf(store.part, laidOut()) ? 'too' : 'does not';
              throw new Error(
                `seed ${seed}, mode ${mode}: ${fault}; a new layout ${fresh}\n${steps.join('\n')}`
              );
            }
          }
        }
      expect(edits).toBeGreaterThan(seeds * STEPS);
    });
});
