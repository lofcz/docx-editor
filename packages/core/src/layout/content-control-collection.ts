// The content controls that a part declares, in document order, without their place on a page.
//
// Parts are immutable and an edit shares every block that it does not touch, so the controls of a
// block are read once for the block. A control that holds other controls keeps their list as well:
// an edit inside one of many controls of a phase reads that control and those around it.

import { ChildFinder } from '../store/package/child-edits.ts';
import { CONTROL, holdsNone } from '../store/package/paragraph-content-flags.ts';
import { FieldResultsModeMemo } from '../store/package/field-result-mode.ts';
import type {
  OoxmlElement,
  OoxmlNode,
  OoxmlParagraphNode,
  OoxmlPart,
} from '@docx-editor.dev/core/store';
import { isInlineRunContainer, MAX_INLINE_CONTAINER_DEPTH } from '../store/package/ooxml-shared.ts';
import { paragraphOffsetIndex } from '../store/store/tree-op-segments.ts';
import { blockStoryContainerChildren, storyRootsOf } from '../store/package/story-blocks.ts';
import {
  MAX_CONTENT_CONTROL_NESTING as MAX_SDT_NESTING,
  contentControlContentChildren,
  isContentControl,
} from '../store/package/content-control-walk.ts';
import {
  contentControlPropertiesOf,
  controlLevelOf,
  parseContentControlLock,
  propertyVal,
} from './content-control-properties.ts';
import { contentControlSubtreeToken } from './content-control-context-token.ts';
import type { ContentControlLevel, ContentControlLock } from './semantic-records.ts';

export interface CollectedControl {
  readonly control: OoxmlElement;
  readonly nestingDepth: number;
  readonly lockStack: readonly ContentControlLock[];
  readonly level: ContentControlLevel;
  readonly paragraphId?: string;
  readonly range?: { readonly start: number; readonly end: number };
  readonly blockIds: readonly string[];
}

/** The controls of one part: for each top-level block that holds some, and all of them. */
export class PartControls {
  private all: readonly CollectedControl[] | null = null;
  readonly count: number;

  constructor(readonly lists: readonly (readonly CollectedControl[])[]) {
    let count = 0;
    for (const { length } of lists) count += length;
    this.count = count;
  }

  get controls(): readonly CollectedControl[] {
    return (this.all ??= this.lists.flat());
  }
}

/** Control ranges are model offsets: each field-result mode keeps its own entries. */
const partControls = new FieldResultsModeMemo<OoxmlPart, PartControls>();

/** Same references, same order. */
export function sameRefs<T>(left: readonly T[], right: readonly T[]): boolean {
  if (left.length !== right.length) return false;
  for (let index = 0; index < left.length; index += 1) {
    if (left[index] !== right[index]) return false;
  }
  return true;
}

/** Both say the same of one control. Its content can differ: a letter makes its node anew. */
export function sameControl(left: CollectedControl, right: CollectedControl): boolean {
  return (
    left === right ||
    (left.control.id === right.control.id &&
      left.nestingDepth === right.nestingDepth &&
      left.level === right.level &&
      left.paragraphId === right.paragraphId &&
      left.range?.start === right.range?.start &&
      left.range?.end === right.range?.end &&
      sameRefs(left.blockIds, right.blockIds) &&
      sameRefs(left.lockStack, right.lockStack) &&
      contentControlPropertiesOf(left.control) === contentControlPropertiesOf(right.control))
  );
}

export function collectedControlIndexOf(part: OoxmlPart): PartControls {
  const cached = partControls.get(part);
  if (cached !== undefined) return cached;
  const found = new PartControls(collectControlLists(part));
  partControls.set(part, found);
  return found;
}

/**
 * The controls under a block control, itself first. The nesting around it decides its depth, its
 * locks and what the depth limits leave out.
 */
const nestedControls = new FieldResultsModeMemo<
  OoxmlNode,
  {
    readonly depth: number;
    readonly containerDepth: number;
    readonly lockStack: readonly ContentControlLock[];
    readonly controls: readonly CollectedControl[];
  }
>();

const EMPTY_CONTROLS: readonly CollectedControl[] = Object.freeze([]);

function collectControlLists(part: OoxmlPart): readonly (readonly CollectedControl[])[] {
  const out: CollectedControl[] = [];

  const collectBlocks = (nodes: readonly OoxmlNode[], into: string[], containerDepth = 0): void => {
    for (const child of nodes) {
      if (child.kind === 'paragraph' || child.kind === 'table') {
        into.push(child.id);
        continue;
      }
      const nested = blockStoryContainerChildren(child);
      if (nested !== null && containerDepth < MAX_SDT_NESTING) {
        collectBlocks(nested, into, containerDepth + 1);
        continue;
      }
      if (child.kind === 'tableRow' || child.kind === 'tableCell') {
        collectBlocks(child.children, into, containerDepth);
      }
    }
  };

  const walkInline = (
    nodes: readonly OoxmlNode[],
    paragraph: OoxmlParagraphNode,
    depth: number,
    containerDepth: number,
    lockStack: readonly ContentControlLock[]
  ): void => {
    if (containerDepth >= MAX_INLINE_CONTAINER_DEPTH) return;
    for (const child of nodes) {
      if (child.kind === 'textValue' || child.kind === 'paragraphProperties') continue;
      if (isContentControl(child)) {
        // Resolve spans only for actual controls. Ordinary paragraphs must not retain
        // a complete offset index merely because the document's controls are queried.
        const range = paragraphOffsetIndex(paragraph).spanOf(child);
        if (!range) continue;
        const properties = contentControlPropertiesOf(child);
        const lock = parseContentControlLock(propertyVal(properties, 'lock'));
        const nextStack = [...lockStack, lock];
        walkInline(
          contentControlContentChildren(child),
          paragraph,
          depth + 1,
          containerDepth + 1,
          nextStack
        );
        out.push({
          control: child,
          nestingDepth: depth,
          lockStack: nextStack,
          level: 'inline',
          paragraphId: paragraph.id,
          range,
          blockIds: [],
        });
        continue;
      }
      if (isInlineRunContainer(child)) {
        walkInline(child.children, paragraph, depth, containerDepth + 1, lockStack);
      }
    }
  };

  const walkBlocks = (
    nodes: readonly OoxmlNode[],
    depth: number,
    lockStack: readonly ContentControlLock[],
    containerDepth = 0
  ): void => {
    for (const child of nodes) {
      if (child.kind === 'textValue') continue;
      if (child.kind === 'paragraph') {
        if (!holdsNone(child, CONTROL)) walkInline(child.children, child, depth, 0, lockStack);
        continue;
      }
      if (child.kind === 'table') {
        if (contentControlSubtreeToken(child, depth) === '') continue;
        for (const row of child.children) {
          if (row.kind !== 'tableRow' && !isContentControl(row)) continue;
          walkBlocks([row], depth, lockStack, containerDepth);
        }
        continue;
      }
      if (child.kind === 'tableRow' || child.kind === 'tableCell') {
        const children =
          child.kind === 'tableCell'
            ? child.children
            : child.children.filter((cell) => cell.kind === 'tableCell' || isContentControl(cell));
        walkBlocks(children, depth, lockStack, containerDepth);
        continue;
      }
      if (!isContentControl(child)) {
        const nested = blockStoryContainerChildren(child);
        if (nested !== null && containerDepth < MAX_SDT_NESTING)
          walkBlocks(nested, depth, lockStack, containerDepth + 1);
        continue;
      }
      if (depth >= MAX_SDT_NESTING) continue;
      const known = nestedControls.get(child);
      if (
        known?.depth === depth &&
        known.containerDepth === containerDepth &&
        sameRefs(known.lockStack, lockStack)
      ) {
        for (const control of known.controls) out.push(control);
        continue;
      }
      const start = out.length;
      const keep = (): void =>
        nestedControls.set(child, {
          depth,
          containerDepth,
          lockStack,
          controls: out.slice(start),
        });
      const properties = contentControlPropertiesOf(child);
      const lock = parseContentControlLock(propertyVal(properties, 'lock'));
      const nextStack = [...lockStack, lock];
      const level = controlLevelOf(child);
      const content = blockStoryContainerChildren(child) ?? [];
      if (level === 'inline') {
        // Inline at body level is malformed; still walk content for nested discovery.
        walkBlocks(content, depth + 1, nextStack, containerDepth + 1);
        keep();
        continue;
      }
      const blockIds: string[] = [];
      collectBlocks(content, blockIds);
      out.push({
        control: child,
        nestingDepth: depth,
        lockStack: nextStack,
        level,
        blockIds,
      });
      walkBlocks(content, depth + 1, nextStack, containerDepth + 1);
      keep();
    }
  };

  // Per top-level block, memoized on the immutable node: at body level the depth is 0 and
  // the lock stack is empty, so a block's entries are a pure function of its subtree. An empty
  // answer is the SHARED constant, so a replaced block without controls compares as the same.
  // EVERY story the part holds, not a `w:body` child. A header's root is `w:hdr` and a note
  // part's stories hang off `w:footnote` elements, so looking for `body` collected nothing
  // from either — which is why a content control in a header had no record at all, and the
  // caret's geometry then matched whichever BODY control sat at the same page coordinates.
  const lists: (readonly CollectedControl[])[] = [];
  for (const story of storyRootsOf(part)) {
    if (story.root.kind === 'textValue') continue;
    const { children } = story.root;
    for (const at of blocksWithControls.in(children)) {
      const child = children[at]!;
      const cached = topLevelBlockControls.get(child);
      if (cached !== undefined) {
        lists.push(cached);
        continue;
      }
      const before = out.length;
      walkBlocks([child], 0, []);
      const collected = out.length === before ? EMPTY_CONTROLS : Object.freeze(out.slice(before));
      topLevelBlockControls.set(child, collected);
      lists.push(collected);
    }
  }
  return lists;
}

/** The blocks of a story that hold a control. An edit asks only the blocks that it changed. */
const blocksWithControls = new ChildFinder(
  (child) => child.kind !== 'textValue' && contentControlSubtreeToken(child, 0) !== ''
);
const topLevelBlockControls = new FieldResultsModeMemo<OoxmlNode, readonly CollectedControl[]>();
