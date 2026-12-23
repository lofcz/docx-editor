// A page tree that follows version after version equals one made from the last version alone.

import { describe, expect, setDefaultTimeout, test } from 'bun:test';
import { remapPage } from '../../hf-layout.ts';
import { reindexAndRestackPages } from '../../page-restacking.ts';
import type {
  PageRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
} from '../../semantic-records.ts';
import { sequenceChanges } from '../../../store/story-index/sequence-diff.ts';
import { followPages, pagesFrom, type LayoutPages } from '../view/layout-pages.ts';
import { carryPages, pagesOf } from '../view/pages-of-layout.ts';

function randomNumbers(seed: number): () => number {
  let state = seed;
  return () => {
    state = (state * 1664525 + 1013904223) >>> 0;
    return state / 2 ** 32;
  };
}

let nextBlock = 0;

function pageOf(paragraphs: readonly string[], height = 841.9, footer?: string): PageRecord {
  const box = { x: 0, y: 0, width: 595.3, height };
  const fragments = paragraphs.map((paragraphId, index) => ({
    kind: 'paragraph',
    id: `${paragraphId}#0`,
    paragraphId,
    fragmentIndex: 0,
    box: { x: 0, y: index * 14, width: 400, height: 14 },
    lines: [
      {
        id: `${paragraphId}-${nextBlock++}`,
        range: { paragraphId, start: 0, end: 10 },
        box: { x: 0, y: 0, width: 300, height: 14 },
        spans: [],
      },
    ],
  })) as unknown as ParagraphFragmentRecord[];
  const story = {
    kind: 'footer' as const,
    variant: 'default' as const,
    partName: 'word/footer1.xml',
    box: { x: 72, y: 780, width: 400, height: 20 },
    fragments: [],
  };
  return {
    id: 'page-0',
    index: 0,
    box,
    contentBox: { x: 72, y: 72, width: 400, height: height - 144 },
    fragments,
    ...(footer ? { footer: { ...story, rId: footer } } : {}),
  };
}

const newPage = (random: () => number): PageRecord =>
  pageOf(
    Array.from({ length: 1 + Math.floor(random() * 4) }, () => `p${nextBlock++}`),
    random() < 0.2 ? 595.3 : 841.9
  );

/** All that a reader can ask, as plain data. Ids differ between two trees. */
function answers(pages: LayoutPages) {
  return {
    count: pages.pageCount,
    height: pages.height,
    pages: Array.from({ length: pages.count }, (_, index) => {
      const { id, record, ...place } = pages.page(index)!;
      expect(pages.pageById(id)).toBe(pages.page(index)!);
      expect(pages.pageAtHeight(place.top + 1)).toBe(pages.page(index)!);
      const [first] = record.fragments as readonly ParagraphFragmentRecord[];
      return {
        ...place,
        text: record.fragments,
        named: pages.pagesNaming(first!.paragraphId)[0]!.index,
      };
    }),
  };
}

const numberOf = (page: PageRecord): number => page.pageFieldSource?.pageNumber ?? page.index + 1;

/** The number of a page that does not go on from the page before it. */
function restart(list: readonly PageRecord[], index: number): number | null {
  const number = numberOf(list[index]!);
  return number === (index === 0 ? 1 : numberOf(list[index - 1]!) + 1) ? null : number;
}

setDefaultTimeout(120_000);

describe('the pages of a layout', () => {
  test('following random edits equals a tree made from the last list', () => {
    for (let seed = 1; seed <= 6; seed += 1) {
      const random = randomNumbers(seed);
      const pick = (limit: number) => Math.floor(random() * limit);
      let list = reindexAndRestackPages(Array.from({ length: 60 }, () => newPage(random)));
      let pages = pagesFrom(list, 0);
      for (let revision = 1; revision <= 25; revision += 1) {
        const before = pages;
        const next = [...list];
        let touched = 0;
        for (let edit = 1 + pick(3); edit > 0; edit -= 1) {
          const at = pick(next.length);
          const roll = random();
          touched += 1;
          if (roll < 0.4) next.splice(at, 1, newPage(random));
          else if (roll < 0.7) next.splice(at, 0, newPage(random));
          else if (roll < 0.9 && next.length > 5) next.splice(at, 1);
          else {
            // A new number for the section that starts here (w:pgNumType).
            const page = next[at]!;
            next[at] = {
              ...page,
              pageFieldSource: { pageNumber: 1 + pick(9), sectionPageCount: 1 },
            };
          }
        }
        const previous = list;
        list = reindexAndRestackPages(next);
        pages = followPages(pages, list, revision);
        expect(answers(pages)).toEqual(answers(pagesFrom(list, revision)));
        list.forEach((page, index) => {
          expect(pages.page(index)!.top).toBeCloseTo(page.box.y, 4);
          expect(pages.page(index)!.number.value).toBe(
            page.pageFieldSource?.pageNumber ?? index + 1
          );
        });
        // Pages that only moved are the same entries. A page is another one when an edit
        // replaced it, when its number starts anew, or when it follows such a page.
        const numbers = new Map(
          previous.map((page, index) => [page.fragments, restart(previous, index)])
        );
        const renumbered = list.filter(
          (page, index) =>
            numbers.has(page.fragments) && numbers.get(page.fragments) !== restart(list, index)
        ).length;
        const changed = sequenceChanges(before.sheets, pages.sheets);
        expect(
          changed.reduce((sum, run) => sum + run.nextTo - run.nextFrom, 0)
        ).toBeLessThanOrEqual(touched + renumbered);
        // The version before still answers.
        expect(before.page(0)!.index).toBe(0);
        if (revision % 7 === 0) expect(answers(before)).toEqual(answers(before));
      }
    }
  });

  test('an inserted page leaves the later pages as they are, with their footers', () => {
    const list = reindexAndRestackPages(
      Array.from({ length: 30 }, (_, at) => pageOf([`a${at}`], 841.9, 'rId7'))
    );
    const before = pagesFrom(list, 1);
    const inserted = reindexAndRestackPages([
      ...list.slice(0, 4),
      pageOf(['new'], 841.9, 'rId7'),
      ...list.slice(4),
    ]);
    const after = followPages(before, inserted, 2);
    expect(sequenceChanges(before.sheets, after.sheets)).toEqual([
      { from: 4, to: 4, nextFrom: 4, nextTo: 5 },
    ]);
    expect(after.page(20)!.record).toBe(before.page(19)!.record);
    expect(after.page(20)!.id).toBe(before.page(19)!.id);
    expect(after.page(20)!.top).toBeCloseTo(before.page(20)!.top, 6);
    // A page is found by its id without an index of the paragraphs on all pages.
    expect(after.pageById(before.page(19)!.id)).toBe(after.page(20)!);
    expect(after.knownIndexesNaming('a19')).toBeNull();
  });

  test('a page put in between is the new sheet, also when the pages after it are new records', () => {
    const list = reindexAndRestackPages(
      ['a', 'b', 'c', 'd'].map((name) => pageOf([name, `${name}2`]))
    );
    const pages = pagesFrom(list, 0);
    const [a, ...later] = list as [PageRecord, ...PageRecord[]];
    // The flow makes a moved page anew, with a new list of the same blocks.
    const next = reindexAndRestackPages([
      pageOf(['a']),
      pageOf(['a2']),
      ...later.map((page) => ({ ...page, fragments: [...page.fragments] })),
    ]);
    expect(next).not.toContain(a);
    const followed = followPages(pages, next, 1);
    const ids = (of: LayoutPages) => next.map((_, index) => of.page(index)?.id);
    expect(ids(followed).slice(2)).toEqual(ids(pages).slice(1, 4));
    expect(ids(followed)[0]).toBe(ids(pages)[0]);
    expect(followed.changesFrom(pages)).toEqual([{ from: 0, to: 1, nextFrom: 0, nextTo: 2 }]);
  });

  test('a page with new text keeps its id', () => {
    const list = reindexAndRestackPages([pageOf(['a']), pageOf(['b']), pageOf(['c'])]);
    const before = pagesFrom(list, 1);
    const edited = [list[0]!, remapPage(pageOf(['b']), 1, list[1]!.box.y), list[2]!];
    const after = followPages(before, edited, 2);
    expect(after.page(1)!.id).toBe(before.page(1)!.id);
    expect(after.page(1)!.record).not.toBe(before.page(1)!.record);
    expect(after.page(2)!.record).toBe(before.page(2)!.record);
  });

  test('a maker that names its changed pages gets the same tree as from a comparison', () => {
    const list = reindexAndRestackPages(['a', 'b', 'c', 'd'].map((id) => pageOf([id])));
    const before = pagesFrom(list, 1);
    const edited = [...list];
    for (const at of [1, 3]) edited[at] = remapPage(pageOf(['new' + at]), at, list[at]!.box.y);
    const named = followPages(before, edited, 2, true, [1, 3]);
    expect(answers(named)).toEqual(answers(followPages(before, edited, 2)));
    expect(sequenceChanges(before.sheets, named.sheets).length).toBe(2);
  });

  test('layouts on the way to the next one, and new lists of the same controls, change no page', () => {
    const control = { id: 'c1' } as unknown as NonNullable<PageRecord['contentControls']>[number];
    const bare = reindexAndRestackPages([pageOf(['a']), pageOf(['b']), pageOf(['c'])]);
    const layoutOf = (revision: number, pages: readonly PageRecord[]) =>
      ({ revision, pages }) as SemanticLayout;
    const withControls = (pages: readonly PageRecord[]) =>
      pages.map((page) => ({ ...page, contentControls: [control] }));
    const first = layoutOf(1, withControls(bare));
    const before = pagesOf(first);
    // The pass changes one page, makes the pages without controls, and wraps them again.
    const passed = layoutOf(2, [
      bare[0]!,
      { ...bare[1]!, fragments: pageOf(['d']).fragments },
      bare[2]!,
    ]);
    const next = layoutOf(2, withControls(passed.pages));
    carryPages(first, passed);
    carryPages(passed, next);
    const after = pagesOf(next);
    expect(after.sharesWith(before)).toBe(true);
    expect(after.changesFrom(before)).toEqual([{ from: 1, to: 2, nextFrom: 1, nextTo: 2 }]);
    expect(answers(after)).toEqual(answers(pagesFrom(next.pages, 2)));
  });

  test('the lines of a split paragraph are found by their offset', () => {
    const list = reindexAndRestackPages([pageOf(['a']), pageOf(['a']), pageOf(['b'])]);
    const second = structuredClone(list[1]!) as unknown as {
      fragments: { lines: { range: { start: number; end: number } }[] }[];
    };
    second.fragments[0]!.lines[0]!.range = {
      ...second.fragments[0]!.lines[0]!.range,
      start: 11,
      end: 20,
    };
    const pages = pagesFrom([list[0]!, second as unknown as PageRecord, list[2]!], 1);
    expect(pages.pageOf({ block: 'a', offset: 3 })!.index).toBe(0);
    expect(pages.pageOf({ block: 'a', offset: 15 })!.index).toBe(1);
    expect(pages.pagesNaming('a').map((page) => page.index)).toEqual([0, 1]);
    expect(pages.pageOf({ block: 'gone', offset: 0 })).toBeUndefined();
  });
});
