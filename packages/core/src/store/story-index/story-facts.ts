// What a run of a story holds, as sums that can be joined.
//
// Readers ask the story for places: the third footnote, the section of a paragraph, the number
// of a list item, the last sure page start before a block. With these sums on every node of the
// story index such a question reads one path instead of every block.

import { noteReferenceKindOf } from '../package/note-nodes.ts';
import type { OoxmlElement, OoxmlNode, OoxmlParagraphNode } from '../package/ooxml-tree.ts';
import { mayHaveRevisionSite } from '../store/revision-site-candidates.ts';
import { paragraphLength } from '../store/tree-op-segments.ts';
import { joinListCounts, listItemCounts, NO_LISTS, type ListCounts } from './list-counts.ts';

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
  readonly lists: ListCounts;
}

/** The facts that are plain counts. */
export type StoryCount = Exclude<keyof StoryFacts, 'lists'>;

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
  inlineDrawings: 0,
  anchoredDrawings: 0,
  controls: 0,
  tables: 0,
  floatingTables: 0,
  revisions: 0,
  lists: NO_LISTS,
});

/** What the styles and the numbering of a package make of a paragraph. */
export interface ParagraphRole {
  /**
   * The list the paragraph counts in, and its level from 0; null outside lists. The reader of
   * the numbering numbers its lists from 0: paragraphs with one number count together.
   */
  readonly list: { readonly number: number; readonly level: number } | null;
  readonly heading: boolean;
  /** `w:pageBreakBefore` holds. */
  readonly startsPage: boolean;
  readonly keepsNext: boolean;
  /** The paragraph mark is hidden. */
  readonly hidden: boolean;
  /** `w:framePr` holds. */
  readonly frame: boolean;
}

/** What the paragraph's own properties say, for a store without a reader of the styles. */
export const PLAIN_ROLE: ParagraphRole = Object.freeze({
  list: null,
  heading: false,
  startsPage: false,
  keepsNext: false,
  hidden: false,
  frame: false,
});

/** An index is made for one reader; other styles or other numbering need another index. */
export type ParagraphRoles = (paragraph: OoxmlParagraphNode) => ParagraphRole;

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
    inlineDrawings: left.inlineDrawings + right.inlineDrawings,
    anchoredDrawings: left.anchoredDrawings + right.anchoredDrawings,
    controls: left.controls + right.controls,
    tables: left.tables + right.tables,
    floatingTables: left.floatingTables + right.floatingTables,
    revisions: left.revisions + right.revisions,
    lists: joinListCounts(left.lists, right.lists),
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
    for (const instruction of this.open.splice(0)) this.countField(instruction);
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
  const role = roles(paragraph);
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
    lists: role.list ? listItemCounts(role.list.number, role.list.level) : NO_LISTS,
  };
}

/** The facts of a node that is no paragraph and holds no blocks, such as a bookmark start. */
export function markerFacts(node: OoxmlNode): StoryFacts {
  const reader = new FactReader();
  reader.read(node);
  reader.finish();
  const revisions = mayHaveRevisionSite(node) ? 1 : 0;
  if (revisions === 0 && Object.keys(reader.counts).length === 0) return NO_FACTS;
  return { ...NO_FACTS, ...reader.counts, revisions };
}

/**
 * The nodes that the notes, fields, marks, controls and drawings of a block stand for, in
 * order. Two versions of a block with the same nodes say the same about them.
 */
export function factHolders(node: OoxmlNode): readonly OoxmlNode[] {
  const holders: OoxmlNode[] = [];
  new FactReader(holders).read(node);
  return holders;
}
