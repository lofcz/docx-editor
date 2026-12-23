// Read and patch the node index as a part goes from one tree state to the next.

import { changedWindow } from './child-edits.ts';
import { sparseNode, type PartIndex } from './ooxml-index-storage.ts';
import type { OoxmlNode } from './ooxml-tree.ts';

/** The parent a path id names (`…#0.1.2` → `…#0.1`), or undefined for any other id. */
export function derivedParentId(id: string): string | undefined {
  const dot = id.lastIndexOf('.');
  const hash = id.lastIndexOf('#');
  return dot > hash && hash >= 0 ? id.slice(0, dot) : undefined;
}

/** The indexed node with `id`: its own entry, or a leaf read through its named parent. */
export function indexedNode(index: PartIndex, id: string): OoxmlNode | undefined {
  const stored = index.nodes.get(id);
  if (stored !== undefined) return stored;
  if (index.sparse) return sparseNode(index, id);
  const parentId = derivedParentId(id);
  const parent = parentId === undefined ? undefined : index.nodes.get(parentId);
  if (!parent || parent.kind === 'textValue') return undefined;
  for (const child of parent.children) if (child.id === id) return child;
  return undefined;
}

/** The parent id of an indexed node, or undefined for the root and unknown ids. */
export function parentIdOf(index: PartIndex, id: string): string | undefined {
  const stored = index.parents.get(id);
  if (stored !== undefined) return stored;
  return indexedNode(index, id) ? derivedParentId(id) : undefined;
}

/** Record `parentId` as `id`'s parent, storing it only when the id does not name it. */
function setParentId(index: PartIndex, id: string, parentId: string): void {
  if (derivedParentId(id) === parentId) index.parents.delete(id);
  else index.parents.set(id, parentId);
}

function removeIndexedSubtree(
  index: PartIndex,
  node: OoxmlNode,
  parentId: string | undefined
): void {
  // Only when the entry still names THIS object under THIS parent: a moved node re-indexed
  // under its new parent must survive the removal sweep of its old position.
  if (index.nodes.get(node.id) === node) {
    if (parentIdOf(index, node.id) !== parentId) return;
    index.nodes.delete(node.id);
    index.parents.delete(node.id);
  }
  if (node.kind === 'textValue') return;
  for (const child of node.children) removeIndexedSubtree(index, child, node.id);
}

function addIndexedSubtree(index: PartIndex, node: OoxmlNode, parentId: string): void {
  if (index.nodes.has(node.id)) index.uniqueIds = false;
  index.nodes.set(node.id, node);
  setParentId(index, node.id, parentId);
  if (node.kind === 'textValue') return;
  for (const child of node.children) addIndexedSubtree(index, child, node.id);
}

/**
 * Bring the index from `oldNode` to `newNode`. Removals finish across the whole changed
 * window before any addition: a node that moved to an earlier parent is dropped from its old
 * place first, so it is added once and the index keeps its proof that ids are unique.
 */
export function diffPatch(
  index: PartIndex,
  oldNode: OoxmlNode,
  newNode: OoxmlNode,
  newParentId: string | null
): void {
  dropRemoved(index, oldNode, newNode, newParentId);
  writeChanged(index, oldNode, newNode, newParentId);
}

/** The changed window of two versions of one element, or null when it holds the same ids in order. */
function movedWindow(
  index: PartIndex,
  oldChildren: readonly OoxmlNode[],
  newChildren: readonly OoxmlNode[],
  aligned: (previous: OoxmlNode, next: OoxmlNode) => void
): { first: number; newPast: number; oldById: Map<string, OoxmlNode> } | null {
  const { first, oldPast, newPast } = changedWindow(oldChildren, newChildren);

  // Formatting w:r (CT_R, ECMA-376 Part 1 §17.3.2.25) and w:p
  // (CT_P, §17.3.1.22) normally preserves the ids and edges of their
  // ancestors. Prove alignment before descending. Moves still need
  // removals before additions and the full parent check below.
  if (index.uniqueIds && oldPast === newPast) {
    let at = first;
    while (at < oldPast && oldChildren[at]!.id === newChildren[at]!.id) at++;
    if (at === oldPast) {
      for (at = first; at < oldPast; at++)
        if (oldChildren[at] !== newChildren[at]) aligned(oldChildren[at]!, newChildren[at]!);
      return null;
    }
  }
  const oldById = new Map<string, OoxmlNode>();
  for (let at = first; at < oldPast; at += 1) {
    const child = oldChildren[at]!;
    if (!oldById.has(child.id)) oldById.set(child.id, child);
  }
  return { first, newPast, oldById };
}

function dropRemoved(
  index: PartIndex,
  oldNode: OoxmlNode,
  newNode: OoxmlNode,
  parentId: string | null
): void {
  if (oldNode === newNode) return;
  if (oldNode.id !== newNode.id) {
    removeIndexedSubtree(index, oldNode, parentId ?? undefined);
    return;
  }
  const newChildren = newNode.kind === 'textValue' ? [] : newNode.children;
  const moved = movedWindow(
    index,
    oldNode.kind === 'textValue' ? [] : oldNode.children,
    newChildren,
    (previous, next) => dropRemoved(index, previous, next, newNode.id)
  );
  if (!moved) return;
  const kept = new Map<string, OoxmlNode>();
  for (let at = moved.first; at < moved.newPast; at += 1) {
    const child = newChildren[at]!;
    if (kept.has(child.id)) index.uniqueIds = false;
    else kept.set(child.id, child);
  }
  for (const [id, child] of moved.oldById) {
    const next = kept.get(id);
    if (next) dropRemoved(index, child, next, newNode.id);
    else removeIndexedSubtree(index, child, newNode.id);
  }
}

function writeChanged(
  index: PartIndex,
  oldNode: OoxmlNode,
  newNode: OoxmlNode,
  newParentId: string | null,
  unchangedEdge = false
): void {
  if (oldNode === newNode) {
    // Identical subtree: every entry inside it is already right. Even its own parent EDGE
    // usually is — the parent kept its id through the rebuild — so only a genuine move to a
    // differently-identified parent writes anything.
    if (!unchangedEdge && newParentId !== null && parentIdOf(index, newNode.id) !== newParentId) {
      setParentId(index, newNode.id, newParentId);
    }
    return;
  }
  if (oldNode.id !== newNode.id) {
    if (newParentId !== null) addIndexedSubtree(index, newNode, newParentId);
    return;
  }
  index.nodes.set(newNode.id, newNode);
  if (!unchangedEdge && newParentId !== null && parentIdOf(index, newNode.id) !== newParentId) {
    setParentId(index, newNode.id, newParentId);
  }
  const newChildren = newNode.kind === 'textValue' ? [] : newNode.children;
  const moved = movedWindow(
    index,
    oldNode.kind === 'textValue' ? [] : oldNode.children,
    newChildren,
    (previous, next) => writeChanged(index, previous, next, newNode.id, true)
  );
  if (!moved) return;
  for (let at = moved.first; at < moved.newPast; at += 1) {
    const child = newChildren[at]!;
    const previous = moved.oldById.get(child.id);
    if (previous) writeChanged(index, previous, child, newNode.id);
    else addIndexedSubtree(index, child, newNode.id);
  }
}
