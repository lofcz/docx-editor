// A page that the rules cannot fill: it throws where nobody asks to be told. Where somebody does, it
// gives up some rules and says so, the text goes on, and what found no place comes later.

import { expect, test } from 'bun:test';
import { paragraph, pictureDocument, words } from '../floats/__tests__/float-stories.ts';
import { createLayoutSession, layoutSemanticDocument } from '../../../index.ts';
import { endsFlow, type FlowToken } from '../../flow-token.ts';
import type { FlowBlock, FlowFacts, PageEnvironment } from '../../page-filler.ts';
import { pageFiller } from '../fill-page.ts';
import type { PageNotes } from '../note-room.ts';
import { PageFaultError, type PageFault } from '../page-fault.ts';
import { cursorAt, flowBlocks, type FilledPage } from './box-source.ts';

const RULES = { compatibilityMode: 15, spacesAddUp: false, markFollowsPageBreak: false };
const { part, options } = pictureDocument(paragraph(words(9)).repeat(14), 15);
const session = createLayoutSession();
layoutSemanticDocument(part, 1, { ...options, session });
const BLOCKS = flowBlocks(session, RULES);
const GEOMETRY = options.geometry!;

const SECTION = {
  columns: [{ x: 0, width: 280 }],
  separator: false,
  left: 0,
  sharesSheet: false,
  balances: false,
};

function fillAll(facts: Partial<FlowFacts>, blocks: readonly FlowBlock[] = BLOCKS) {
  const faults: PageFault[] = [];
  const environment: PageEnvironment = {
    ...{ key: 'page', section: 'section', geometry: GEOMETRY, variant: 'default' },
    ...{ headerBottom: 0, footerTop: 0, notesRestart: 'continuous' },
  };
  const all: FlowFacts = { section: () => SECTION, ...facts };
  const pagesWith = (onFault?: (fault: PageFault) => boolean | void) => {
    const fill = pageFiller({ ...RULES, ...(onFault ? { onFault } : {}) });
    const pages: FilledPage[] = [];
    let start: FlowToken = {
      at: { block: blocks[0]!.id, offset: 0 },
      ...{ spaceAfter: 0, opensSection: true, notes: [], floats: [] },
    };
    while (!endsFlow(start) && pages.length < 50) {
      const first = blocks.findIndex(({ id }) => id === start.at!.block);
      pages.push(fill(start, cursorAt(blocks, first, all), environment));
      start = pages.at(-1)!.end;
    }
    return pages;
  };
  const pages = pagesWith((fault) => {
    faults.push(fault);
  });
  const refuses = () => pagesWith(() => false);
  return { throws: () => pagesWith(), refuses, pages, faults };
}

/** Every line of the story in order: the parts of all pages, each where the one before ended. */
const textOf = (pages: readonly FilledPage[]) =>
  pages.flatMap(({ content }) =>
    content.placed.map(({ block, from, to }) => [block, from.offset, to?.offset ?? null])
  );
const plain = fillAll({});

test('a story without a fault tells of none', () => {
  expect(plain.faults).toEqual([]);
  expect(plain.pages.length).toBeGreaterThan(2);
});

test('notes that never settle wait for a later page, and the text stands', () => {
  // The first notes of a page look at the heights of the separators. These never answer.
  const notes = {
    height: 200,
    get separators(): never {
      throw new PageFaultError('notes-ask-again', 'never settles');
    },
    footnote: () => null,
  } as unknown as PageNotes;
  const { throws, pages, faults } = fillAll({ footnotes: () => notes });
  expect(throws).toThrow('never settles');
  expect(textOf(pages)).toEqual(textOf(plain.pages));
  expect(new Set(faults.map((fault) => JSON.stringify(fault)))).toEqual(
    new Set([
      JSON.stringify({
        kind: 'notes-ask-again',
        block: 'paragraph',
        remedy: 'floats-move-nothing',
      }),
    ])
  );
});

test('floats that cannot be placed at all leave the text alone', () => {
  const broken = new TypeError('words of the document');
  const { throws, pages, faults } = fillAll({
    floats: () => {
      throw broken;
    },
  });
  expect(throws).toThrow(broken);
  expect(textOf(pages)).toEqual(textOf(plain.pages));
  expect(faults[0]).toEqual({
    ...{ kind: 'exception', block: 'paragraph', remedy: 'text-alone' },
    error: broken,
  });
});

test('when every block fails, the fault is told as an error', () => {
  const broken = BLOCKS.map((block): FlowBlock => ({
    ...block,
    get box(): never {
      throw new Error('no text can be measured');
    },
  }));
  expect(() => fillAll({}, broken)).toThrow('no text can be measured');
});

test('a block that no page can hold is passed over, and the others stand', () => {
  const blocks = BLOCKS.map((block, at): FlowBlock => {
    if (at !== 4) return block;
    const { profile } = block.box;
    if (profile.kind !== 'paragraph') return block;
    const lines = {
      ...profile.lines,
      get flags(): never {
        throw new PageFaultError('lost-line', 'no line', 0);
      },
    };
    return { ...block, box: { ...block.box, profile: { ...profile, lines } } };
  });
  const { throws, refuses, pages, faults } = fillAll({}, blocks);
  expect(throws).toThrow('no line');
  expect(refuses).toThrow('no line');
  expect(pages.length).toBeLessThan(50);
  const shown = new Set(textOf(pages).map(([block]) => block));
  expect(BLOCKS.filter(({ id }) => !shown.has(id)).map(({ id }) => id)).toEqual([BLOCKS[4]!.id]);
  // The page before ends in front of it, so that only the block itself is missing.
  expect(new Set(faults.map(({ remedy }) => remedy))).toEqual(
    new Set(['page-cut-short', 'block-passed-over'])
  );
});
