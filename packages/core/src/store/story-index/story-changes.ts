// The change record of one commit, read from the two versions of the document.
//
// Every way to change a document ends in a new package that shares all untouched nodes with the
// one before. The record follows the splices of the lists that differ, from each story down to
// the paragraphs, so it costs the size of the change. An undo, a redo and an update from outside
// go the same way as typing.

import { childSplices, commitChildSplices, wereCompared } from '../package/child-edits.ts';
import type { OoxmlElement, OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { storyKindOf } from '../package/story-blocks.ts';
import type { ContainerSplice, ParagraphChangeKind, StoryChange } from './story-change.ts';
import { factHolders, NO_FACTS, type StoryCount, type StoryFacts } from './story-facts.ts';
import { restartedNums } from './list-state.ts';
import { containerIn, type StoryBlock, type StoryIndexer } from './story-index.ts';

type Fact = keyof StoryFacts;
type Splices = typeof commitChildSplices;

const COUNTS = (Object.keys(NO_FACTS) as Fact[]).filter(
  (fact): fact is StoryCount => fact !== 'lists' && fact !== 'listRestarts' && fact !== 'uses'
);
/** Facts that say what a paragraph holds, not how often: other content needs a new reading. */
const CONTENT_FACTS: readonly StoryCount[] = [
  'sections',
  'footnotes',
  'endnotes',
  'bookmarks',
  'fields',
  'contentsFields',
  'pageFields',
  'sequenceFields',
  'inlineDrawings',
  'anchoredDrawings',
  'controls',
  'floatingTables',
];

/** A story in both versions; null where a version does not have it. */
interface StoryPair {
  readonly before: OoxmlElement | null;
  readonly after: OoxmlElement | null;
}

/** The changed stories between two versions of a part, each with its root in the later one. */
export function storyChanges(
  before: OoxmlPart | undefined,
  after: OoxmlPart | undefined,
  indexer: StoryIndexer,
  previousIndexer: StoryIndexer = indexer
): ReadChange[] {
  return storyPairs(before?.root ?? null, after?.root ?? null, commitChildSplices).map((pair) => {
    const reader = new ChangeReader(indexer, previousIndexer);
    return { change: reader.read(pair), root: pair.after, restarts: reader.restarts };
  });
}

/** A change with what the store follows it by. */
export interface ReadChange {
  readonly change: StoryChange;
  /** The story in the later version; null when it is gone. */
  readonly root: OoxmlElement | null;
  /** The `w:num` that a changed paragraph of either version can restart. */
  readonly restarts: ReadonlySet<number>;
}

/**
 * Join the edits between two versions of a part to one step, so that going back from `after` to
 * `before` compares nothing. For an undo entry that collects several commits.
 */
export function relateStories(before: OoxmlPart, after: OoxmlPart): void {
  const relate = (from: OoxmlElement, to: OoxmlElement): void => {
    if (from === to) return;
    for (const splice of childSplices(from.children, to.children))
      for (const { old, now } of pairsOf(from.children, to.children, splice)) {
        const [a, b] = [old && containerOf(old), now && containerOf(now)];
        if (a && b) relate(a, b);
      }
  };
  for (const pair of storyPairs(before.root, after.root, childSplices))
    if (pair.before && pair.after) relate(pair.before, pair.after);
}

const containerOf = (node: OoxmlNode): OoxmlElement | null =>
  node.kind === 'textValue' ? null : containerIn(node);

/** Story roots that differ. Parts of a note story part that did not change are not read. */
function storyPairs(
  before: OoxmlNode | null,
  after: OoxmlNode | null,
  splicesOf: Splices
): StoryPair[] {
  if (before === after) return [];
  const old = before?.kind === 'textValue' ? null : before;
  const now = after?.kind === 'textValue' ? null : after;
  if ((old && storyKindOf(old)) || (now && storyKindOf(now)))
    return [
      { before: old && storyKindOf(old) ? old : null, after: now && storyKindOf(now) ? now : null },
    ];
  const oldChildren = old?.children ?? [];
  const children = now?.children ?? [];
  return splicesOf(oldChildren, children).flatMap((splice) =>
    pairsOf(oldChildren, children, splice).flatMap((pair) =>
      storyPairs(pair.old, pair.now, splicesOf)
    )
  );
}

interface NodePair {
  readonly old: OoxmlNode | null;
  readonly now: OoxmlNode | null;
}

/**
 * The nodes of a splice, paired by id. A node that stands before one it used to follow counts as
 * gone from its old place and new at the other: a pair keeps the order.
 */
function pairsOf(
  before: readonly OoxmlNode[],
  after: readonly OoxmlNode[],
  splice: { from: number; to: number; nextFrom: number; nextTo: number }
): NodePair[] {
  const places = new Map<string, number>();
  for (let at = splice.from; at < splice.to; at += 1) places.set(before[at]!.id, at);
  const pairs: NodePair[] = [];
  let next = splice.from;
  for (let at = splice.nextFrom; at < splice.nextTo; at += 1) {
    const now = after[at]!;
    const place = places.get(now.id);
    const old = place === undefined || place < next ? null : before[place]!;
    if (!old || old.kind !== now.kind) {
      pairs.push({ old: null, now });
      continue;
    }
    for (; next < place!; next += 1) pairs.push({ old: before[next]!, now: null });
    next = place! + 1;
    pairs.push({ old, now });
  }
  for (; next < splice.to; next += 1) pairs.push({ old: before[next]!, now: null });
  return pairs;
}

class ChangeReader {
  private readonly splices: ContainerSplice[] = [];
  private readonly paragraphs = new Map<string, ParagraphChangeKind>();
  private readonly facts = new Set<Fact>();
  private derived = false;
  readonly restarts = new Set<number>();

  constructor(
    private readonly indexer: StoryIndexer,
    private readonly previousIndexer: StoryIndexer
  ) {}

  read({ before, after }: StoryPair): StoryChange {
    this.container(before, after);
    return {
      story: (after ?? before)!.id,
      splices: this.splices,
      paragraphs: this.paragraphs,
      facts: this.facts,
      derived: this.derived,
    };
  }

  private container(before: OoxmlElement | null, after: OoxmlElement | null): void {
    const old = before?.children ?? [];
    const now = after?.children ?? [];
    const container = (after ?? before)!.id;
    const inside: NodePair[] = [];
    const splices = commitChildSplices(old, now);
    this.derived ||= wereCompared(splices);
    for (const splice of splices) {
      this.splices.push({ container, ...splice });
      inside.push(...pairsOf(old, now, splice));
    }
    for (const pair of inside) {
      if (pair.old && pair.now) this.changed(pair.old, pair.now);
      else if (pair.old) this.structure(this.previousIndexer.block(pair.old));
      else this.structure(this.indexer.block(pair.now!));
    }
  }

  private changed(old: OoxmlNode, now: OoxmlNode): void {
    const from = containerOf(old);
    const to = containerOf(now);
    if (from && to) {
      // The wrapper of a control, and the properties of a table: what is not a block inside.
      this.compare(
        this.previousIndexer.own(old as OoxmlElement, from),
        this.indexer.own(now as OoxmlElement, to)
      );
      if (from.id === to.id) return this.container(from, to);
    }
    if (from || to) {
      this.structure(this.previousIndexer.block(old));
      this.structure(this.indexer.block(now));
      return;
    }
    const before = this.previousIndexer.block(old).facts;
    const after = this.indexer.block(now).facts;
    const sameFacts = this.compare(before, after);
    if (before.lists !== after.lists || before.listRestarts !== after.listRestarts) {
      this.noteRestarts(before);
      this.noteRestarts(after);
    }
    if (
      CONTENT_FACTS.some((fact) => before[fact] > 0 || after[fact] > 0) &&
      !sameNodes(factHolders(old), factHolders(now))
    )
      for (const fact of CONTENT_FACTS)
        if (before[fact] > 0 || after[fact] > 0) this.facts.add(fact);
    if (old.kind !== 'paragraph' || now.kind !== 'paragraph') return;
    // The text of a heading is what contents and outlines show.
    for (const fact of ['headings', 'revisions'] as const)
      if (after[fact] > 0) this.facts.add(fact);
    const sameProperties = propertiesOf(old) === propertiesOf(now);
    if (!sameProperties)
      for (const fact of ['frames', 'lists'] as const)
        if (holds(before, fact) || holds(after, fact)) this.facts.add(fact);
    // A block that another place already named as moved stays so.
    if (!this.paragraphs.has(now.id))
      this.paragraphs.set(now.id, sameProperties && sameFacts ? 'text' : 'properties');
  }

  private noteRestarts(facts: StoryFacts): void {
    for (const num of restartedNums(facts.listRestarts)) this.restarts.add(num);
  }

  /** Every paragraph in a block that is new or gone. */
  private structure(block: StoryBlock): void {
    this.noteRestarts(block.facts);
    for (const fact of [...COUNTS, 'lists' as const])
      if (holds(block.facts, fact)) this.facts.add(fact);
    const visit = ({ node, content }: StoryBlock): void => {
      if (node.kind === 'paragraph') this.paragraphs.set(node.id, 'structure');
      if (content) for (const inner of content.blocks.iterate()) visit(inner);
    };
    visit(block);
  }

  /** Name the facts that differ. The answer leaves out the length of the text. */
  private compare(before: StoryFacts, after: StoryFacts): boolean {
    let same = true;
    for (const fact of [...COUNTS, 'lists' as const]) {
      if (before[fact] === after[fact]) continue;
      this.facts.add(fact);
      if (fact !== 'text') same = false;
    }
    return same;
  }
}

const holds = (facts: StoryFacts, fact: StoryCount | 'lists'): boolean =>
  fact === 'lists' ? facts.lists !== NO_FACTS.lists : facts[fact] > 0;

const propertiesOf = (paragraph: OoxmlElement): OoxmlNode | undefined =>
  paragraph.children.find((child) => child.kind !== 'textValue' && child.localName === 'pPr');

const sameNodes = (a: readonly OoxmlNode[], b: readonly OoxmlNode[]): boolean =>
  a.length === b.length && a.every((node, at) => node === b[at]);
