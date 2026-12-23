// What a run of a story holds, as sums that can be joined.
//
// Readers ask the story for places: the third footnote, the section of a paragraph, the number
// of a list item, the last sure page start before a block. With these sums on every node of the
// story index such a question reads one path instead of every block.

import { noteReferenceKindOf } from '../package/note-nodes.ts';
import type { OoxmlElement, OoxmlNode, OoxmlParagraphNode } from '../package/ooxml-tree.ts';
import { mayHaveRevisionSite } from '../store/revision-site-candidates.ts';
import { paragraphLength } from '../store/tree-op-segments.ts';
import {
  joinLists,
  joinRestarts,
  NO_LISTS,
  NO_RESTARTS,
  UNREAD_LISTS,
  type ListEffects,
  type ListItem,
} from './list-state.ts';
import { NumberTrees, type NumberTree } from './number-tree.ts';

/** Sums over a run of blocks. */
export interface StoryFacts {
  readonly paragraphs: number;
  /** Model length of the paragraphs, without paragraph marks. */
  readonly text: number;
  /**
   * Section marks: `w:sectPr` of a paragraph or of the body (ECMA-376 Part 1, 17.6.17-18).
   * Whether a section opens a page is a property of its own mark, at its end (`w:type`,
   * 17.6.22), so the page start after a mark is read from the next one.
   */
  readonly sections: number;
  /** Paragraphs that start a page or hold a page break. */
  readonly pageBreaks: number;
  readonly headings: number;
  /** Paragraphs without a visible mark, which can join the next one. */
  readonly hidden: number;
  /** `w:keepNext` (17.3.1.15) of paragraphs. For those in cells, without the table style. */
  readonly keepsNext: number;
  /** Paragraphs in a text frame (`w:framePr`, 17.3.1.11). */
  readonly frames: number;
  readonly footnotes: number;
  readonly endnotes: number;
  readonly bookmarks: number;
  /** Fields of every kind: complex ones by their start, and simple ones. */
  readonly fields: number;
  /** `TOC` fields. */
  readonly contentsFields: number;
  /** Fields whose result depends on the pages: `PAGE`, `NUMPAGES`, `SECTIONPAGES`, `PAGEREF`. */
  readonly pageFields: number;
  /** `SEQ` fields. */
  readonly sequenceFields: number;
  /**
   * What the sums cannot say of lists, because it depends on what stands before it: `LISTNUM`
   * fields, paragraphs that leave a field code open, and rows in a control that continue a
   * vertical merge. A story with one of them counts its lists by a walk.
   */
  readonly listExceptions: number;
  readonly inlineDrawings: number;
  /** Drawings placed against a paragraph or a page. Text can wrap around them. */
  readonly anchoredDrawings: number;
  /** Content controls around blocks and inside paragraphs. */
  readonly controls: number;
  readonly tables: number;
  /** Tables placed against a paragraph or a page (`w:tblpPr`, 17.4.57). */
  readonly floatingTables: number;
  /** Blocks that can hold a tracked change. */
  readonly revisions: number;
  /** What the run does to the counters of each list. Throws while the numbering is not read. */
  readonly lists: ListEffects;
  /** Items that can restart their `w:num`, by `w:num` (`list-state.ts`). */
  readonly listRestarts: NumberTree<number>;
  /**
   * How many paragraphs depend on a style, by the numbers that {@link ParagraphRole.uses} gives.
   * It finds the paragraphs to read again after a change of the styles or the numbering.
   */
  readonly uses: NumberTree<number>;
}

/** The facts that are plain counts. */
export type StoryCount = Exclude<keyof StoryFacts, 'lists' | 'listRestarts' | 'uses'>;

const useTrees = new NumberTrees<number>((left, right) => left + right);

/** Whether a run holds a paragraph that depends on one of `numbers`. */
export function usesAny(facts: StoryFacts, numbers: ReadonlySet<number>): boolean {
  if (facts.uses.used === 0) return false;
  for (const number of numbers) if (useTrees.get(facts.uses, number)) return true;
  return false;
}

/** One tree per use, so that paragraphs of one style share it and the joins above. */
const singleUses = new Map<number, NumberTree<number>>();
function useOf(number: number): NumberTree<number> {
  let tree = singleUses.get(number);
  if (!tree) singleUses.set(number, (tree = useTrees.of(number, 1)));
  return tree;
}

export const NO_FACTS: StoryFacts = Object.freeze({
  paragraphs: 0,
  text: 0,
  sections: 0,
  pageBreaks: 0,
  headings: 0,
  hidden: 0,
  keepsNext: 0,
  frames: 0,
  footnotes: 0,
  endnotes: 0,
  bookmarks: 0,
  fields: 0,
  contentsFields: 0,
  pageFields: 0,
  sequenceFields: 0,
  listExceptions: 0,
  inlineDrawings: 0,
  anchoredDrawings: 0,
  controls: 0,
  tables: 0,
  floatingTables: 0,
  revisions: 0,
  lists: NO_LISTS,
  listRestarts: NO_RESTARTS,
  uses: useTrees.empty,
});

/** What the styles and the numbering of a package make of a paragraph. */
export interface ParagraphRole {
  /**
   * The paragraph as a list item; null outside lists. Undefined when the reader does not read the
   * numbering; `StoryFacts.lists` then throws.
   */
  readonly list: ListItem | null | undefined;
  /** What of the styles and the numbering the other members come from, as small numbers. */
  readonly uses: readonly number[];
  readonly heading: boolean;
  /** `w:pageBreakBefore` holds. */
  readonly startsPage: boolean;
  readonly keepsNext: boolean;
  /** The paragraph mark is hidden. */
  readonly hidden: boolean;
  /** `w:framePr` holds. */
  readonly frame: boolean;
}

/** An ordinary paragraph outside lists, whatever its properties say. */
export const PLAIN_ROLE: ParagraphRole = Object.freeze({
  list: null,
  uses: [],
  heading: false,
  startsPage: false,
  keepsNext: false,
  hidden: false,
  frame: false,
});

/** Reads the roles of paragraphs under one version of the styles and the numbering. */
export interface ParagraphRoles {
  of(paragraph: OoxmlParagraphNode): ParagraphRole;
  /**
   * The numbers in `uses` that stand for something else than in `earlier`. A paragraph that uses
   * none of them has the role it had. Null when every paragraph has to be read again.
   */
  changedSince(earlier: ParagraphRoles): ReadonlySet<number> | null;
  /**
   * The ids of the cells of `row` that continue a vertical merge from `above`. Without a row
   * above no cell does; for an undefined one, all that would continue one if it were there.
   */
  continuedCells(row: OoxmlElement, above: OoxmlNode | null | undefined): ReadonlySet<string>;
}

export function joinFacts(left: StoryFacts, right: StoryFacts): StoryFacts {
  if (right === NO_FACTS) return left;
  if (left === NO_FACTS) return right;
  return {
    paragraphs: left.paragraphs + right.paragraphs,
    text: left.text + right.text,
    sections: left.sections + right.sections,
    pageBreaks: left.pageBreaks + right.pageBreaks,
    headings: left.headings + right.headings,
    hidden: left.hidden + right.hidden,
    keepsNext: left.keepsNext + right.keepsNext,
    frames: left.frames + right.frames,
    footnotes: left.footnotes + right.footnotes,
    endnotes: left.endnotes + right.endnotes,
    bookmarks: left.bookmarks + right.bookmarks,
    fields: left.fields + right.fields,
    contentsFields: left.contentsFields + right.contentsFields,
    pageFields: left.pageFields + right.pageFields,
    sequenceFields: left.sequenceFields + right.sequenceFields,
    listExceptions: left.listExceptions + right.listExceptions,
    inlineDrawings: left.inlineDrawings + right.inlineDrawings,
    anchoredDrawings: left.anchoredDrawings + right.anchoredDrawings,
    controls: left.controls + right.controls,
    tables: left.tables + right.tables,
    floatingTables: left.floatingTables + right.floatingTables,
    revisions: left.revisions + right.revisions,
    lists: joinLists(left.lists, right.lists),
    listRestarts: joinRestarts(left.listRestarts, right.listRestarts),
    uses: useTrees.join(left.uses, right.uses),
  };
}

const attributeOf = (node: OoxmlElement, name: string): string | undefined =>
  node.attributes.find((attribute) => attribute.localName === name)?.value;

const FIELD_FACTS: ReadonlyMap<string, StoryCount> = new Map([
  ['TOC', 'contentsFields'],
  ['PAGE', 'pageFields'],
  ['NUMPAGES', 'pageFields'],
  ['SECTIONPAGES', 'pageFields'],
  ['PAGEREF', 'pageFields'],
  ['SEQ', 'sequenceFields'],
  ['LISTNUM', 'listExceptions'],
]);
/** Longer than any field name, so a long instruction is not collected. */
const MAX_FIELD_NAME = 64;

const isControlProperties = (node: OoxmlNode): boolean =>
  node.kind !== 'textValue' && node.localName === 'sdtPr';

/** Counts one node and what is in it. Fields need the text of the nodes between their marks. */
class FactReader {
  readonly counts: Partial<Record<StoryCount, number>> = {};

  /** `holders` takes the nodes whose own content the facts stand for. */
  constructor(private readonly holders?: OoxmlNode[]) {}

  /** Instructions of the open complex fields, innermost last; null once the result starts. */
  private readonly open: (string | null)[] = [];

  read(node: OoxmlNode): void {
    if (node.kind === 'textValue' || isOutsideBlock(node)) return;
    this.countNode(node);
    for (const child of node.children) this.read(child);
  }

  /** Classify the fields whose instruction the block leaves open. */
  finish(): void {
    for (const instruction of this.open.splice(0)) {
      this.countField(instruction);
      if (instruction !== null) this.add('listExceptions');
    }
  }

  private add(fact: StoryCount, node?: OoxmlElement): void {
    this.counts[fact] = (this.counts[fact] ?? 0) + 1;
    if (node) this.holders?.push(node);
  }

  private countField(instruction: string | null): void {
    if (instruction === null) return;
    const name = instruction
      .trimStart()
      .split(/[\s\\]/, 1)[0]!
      .toUpperCase();
    const fact = FIELD_FACTS.get(name);
    if (fact) this.add(fact);
  }

  private countNode(node: OoxmlElement): void {
    switch (node.localName) {
      case 'bookmarkStart':
        return this.add('bookmarks', node);
      case 'sectPr':
        return this.add('sections', node);
      case 'sdt':
        // Typing inside a control makes a new wrapper; its properties are what it says.
        this.holders?.push(...node.children.filter(isControlProperties));
        return this.add('controls');
      case 'tblpPr':
        return this.add('floatingTables', node);
      case 'inline':
      case 'object':
        return this.add('inlineDrawings', node);
      case 'anchor':
        return this.add('anchoredDrawings', node);
      case 'pict':
        return this.add(isPlacedPicture(node) ? 'anchoredDrawings' : 'inlineDrawings', node);
      case 'fldSimple':
        this.add('fields', node);
        return this.countField(attributeOf(node, 'instr') ?? '');
      case 'fldChar':
        this.holders?.push(node);
        return this.countFieldMark(attributeOf(node, 'fldCharType'));
      case 'instrText': {
        this.holders?.push(node);
        const at = this.open.length - 1;
        const instruction = this.open[at];
        if (typeof instruction === 'string' && instruction.length < MAX_FIELD_NAME)
          this.open[at] = instruction + textOf(node);
        return;
      }
      default: {
        const note = noteReferenceKindOf(node);
        if (note) this.add(note === 'footnote' ? 'footnotes' : 'endnotes', node);
      }
    }
  }

  private countFieldMark(type: string | undefined): void {
    if (type === 'begin') {
      this.add('fields');
      this.open.push('');
    } else if (type === 'separate' && this.open.length > 0) {
      this.countField(this.open[this.open.length - 1]!);
      this.open[this.open.length - 1] = null;
    } else if (type === 'end') this.countField(this.open.pop() ?? null);
  }
}

/**
 * Parts of a block that hold nothing of the block's own: the fallback copy of a drawing
 * (`mc:Fallback`), text box stories, and the earlier properties inside a change record.
 */
function isOutsideBlock(node: OoxmlElement): boolean {
  return (
    node.localName === 'Fallback' ||
    node.localName === 'txbxContent' ||
    (node.localName.endsWith('Change') && node.localName !== 'numberingChange')
  );
}

const textOf = (node: OoxmlElement): string =>
  node.children.map((child) => (child.kind === 'textValue' ? child.value : '')).join('');

/** A VML shape with `position:absolute` in its style (ECMA-376 Part 4, 19.1.2.19). */
function isPlacedPicture(picture: OoxmlElement): boolean {
  return picture.children.some(
    (child) =>
      child.kind !== 'textValue' &&
      /(^|;)\s*position\s*:\s*absolute/i.test(attributeOf(child, 'style') ?? '')
  );
}

/** A page break in the text: `w:br w:type="page"` (ECMA-376 Part 1, 17.3.3.1). */
function holdsPageBreak(node: OoxmlNode): boolean {
  if (node.kind === 'textValue' || isOutsideBlock(node)) return false;
  if (node.localName === 'br') return attributeOf(node, 'type') === 'page';
  return node.children.some(holdsPageBreak);
}

/** The facts of a paragraph. */
export function paragraphFacts(paragraph: OoxmlParagraphNode, roles: ParagraphRoles): StoryFacts {
  const reader = new FactReader();
  reader.read(paragraph);
  reader.finish();
  const role = roles.of(paragraph);
  return {
    ...NO_FACTS,
    ...reader.counts,
    paragraphs: 1,
    text: paragraphLength(paragraph),
    pageBreaks: role.startsPage || holdsPageBreak(paragraph) ? 1 : 0,
    headings: role.heading ? 1 : 0,
    hidden: role.hidden ? 1 : 0,
    keepsNext: role.keepsNext ? 1 : 0,
    frames: role.frame ? 1 : 0,
    revisions: mayHaveRevisionSite(paragraph) ? 1 : 0,
    lists: role.list ? role.list.effects : role.list === null ? NO_LISTS : UNREAD_LISTS,
    listRestarts: role.list?.restartCounts ?? NO_RESTARTS,
    uses: role.uses.reduce((uses, number) => useTrees.join(uses, useOf(number)), useTrees.empty),
  };
}

/** The facts of a node that is no paragraph and holds no blocks, such as a bookmark start. */
export function markerFacts(node: OoxmlNode): StoryFacts {
  let facts = markers.get(node);
  if (!facts) {
    const reader = new FactReader();
    reader.read(node);
    reader.finish();
    const revisions = mayHaveRevisionSite(node) ? 1 : 0;
    facts =
      revisions === 0 && Object.keys(reader.counts).length === 0
        ? NO_FACTS
        : { ...NO_FACTS, ...reader.counts, revisions };
    markers.set(node, facts);
  }
  return facts;
}

/** The properties of a control stay the same node while its content changes. */
const markers = new WeakMap<OoxmlNode, StoryFacts>();

/**
 * The nodes that the notes, fields, marks, controls and drawings of a block stand for, in
 * order. Two versions of a block with the same nodes say the same about them.
 */
export function factHolders(node: OoxmlNode): readonly OoxmlNode[] {
  const holders: OoxmlNode[] = [];
  new FactReader(holders).read(node);
  return holders;
}
