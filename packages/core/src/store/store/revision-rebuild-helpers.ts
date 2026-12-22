import { isMcPrefixListAttribute } from '../package/ooxml-serialize-namespaces.ts';
import { MAX_XML_DEPTH, XML_DEFAULT_MAX_ELEMENTS } from '../package/xml-reader.ts';
import { PackageEditRefusal, isPackageEditRefusal } from './package-edit-refusal.ts';
import type { TreeOpRejection } from './tree-op-types.ts';
// Node-level helpers for rebuilding a part after a tracked-change decision.

import { parentNodeOf } from '../package/ooxml-edit.ts';
import { retainedRangeMarkers } from './retained-range-markers.ts';
import { declaredLockOf } from './tree-op-nodes.ts';
import { coalesced, isRunProperties } from './tree-op-tracked.ts';
import { equivalentNodes } from './ooxml-node-equality.ts';
import { hasOriginMetadata } from './run-origin-metadata.ts';
import { sameRevision } from './same-revision.ts';
import {
  WML_NAMESPACE_URI,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPart,
} from '../package/ooxml-tree.ts';

export type Resolution = 'unwrap' | 'remove' | 'restore';

/** Where the content of the last decided wrapper starts and ends in the rebuilt child list. */
export interface DecidedSpan {
  readonly wrapper: OoxmlElement;
  readonly from: number;
  readonly to: number;
}

/**
 * Push the content one decision keeps from `wrapper`, with adjacent same-format text runs
 * joined, and return where it starts.
 *
 * Shared text can hold one change as several runs, or several adjacent wrappers, split where
 * another edit once fell, while a peer holds the same change as one run. Inside the change the
 * split means nothing. Once the decision makes the content ordinary text, the split would show
 * and differ between peers, so every peer joins the runs the same way. `before` is the span of
 * the wrapper just before this one, if it was decided too: the same change joins across it.
 */
export function pushDecidedContent(
  out: OoxmlNode[],
  wrapper: OoxmlElement,
  kept: readonly OoxmlNode[],
  before: DecidedSpan | null,
  mint: () => string
): DecidedSpan {
  const continues =
    before !== null &&
    before.to === out.length &&
    before.wrapper.kind === wrapper.kind &&
    sameRevision(before.wrapper, wrapper);
  const from = continues ? before.from : out.length;
  // Same-format runs join in one pass: each is collected once, and the joined run is built once
  // per group, so a change of many tab or break runs stays linear.
  let group: JoinGroup | null = null;
  const flush = () => {
    if (group) out.push(joinedGroup(mint, group));
    group = null;
  };
  const add = (node: OoxmlNode) => {
    const parts = joinableParts(node);
    if (group && parts && equivalentNodes(group.properties, parts.properties)) {
      for (const child of parts.content) group.content.push(child);
      group.count++;
      return;
    }
    flush();
    if (parts)
      group = { first: node, properties: parts.properties, content: [...parts.content], count: 1 };
    else out.push(node);
  };
  const previous = out.length > from ? out.pop() : undefined;
  if (previous !== undefined) add(previous);
  for (const node of kept) add(node);
  flush();
  return { wrapper, from, to: out.length };
}

/** Run content a join may concatenate: characters, tabs and breaks, never atoms or fields. */
const JOINABLE_CONTENT = new Set(['text', 'deletedText', 'tab', 'hardBreak']);

/** One run for two adjacent runs of the same format that hold only joinable content. */
const hasForeignAttributes = (node: OoxmlNode): boolean =>
  hasOriginMetadata(node) ||
  (node.kind !== 'textValue' &&
    node.attributes.some((attr) => attr.namespaceUri !== WML_NAMESPACE_URI));

interface JoinGroup {
  readonly first: OoxmlNode;
  readonly properties: readonly OoxmlNode[];
  readonly content: OoxmlNode[];
  count: number;
}

/** A run's properties and content when it may join a neighbour: it holds only joinable content. */
function joinableParts(node: OoxmlNode): { properties: OoxmlNode[]; content: OoxmlNode[] } | null {
  if (node.kind !== 'run' || hasForeignAttributes(node)) return null;
  const content = node.children.filter((child) => !isRunProperties(child));
  if (
    content.length === 0 ||
    !content.every((child) => JOINABLE_CONTENT.has(child.kind) && !hasOriginMetadata(child))
  )
    return null;
  return { properties: node.children.filter(isRunProperties), content };
}

/** One run for a group of adjacent runs of the same format; a lone run stays as it is. */
function joinedGroup(mint: () => string, group: JoinGroup): OoxmlNode {
  if (group.count === 1) return group.first;
  const children: OoxmlNode[] = [...group.properties];
  for (const child of coalesced(mint, group.content)) children.push(child);
  return { ...group.first, children } as OoxmlNode;
}

/**
 * What a removal must keep of the content it removes. A control locked against removal
 * (`sdtLocked`, `sdtContentLocked`) stays, emptied, where the removed content held it, and the
 * decision then restores its placeholder. A range marker whose partner is outside the removed
 * content stays where it stood, so the pair stays whole (`retained-range-markers.ts`); `drop`
 * names markers the decision spends, such as the range of a decided move.
 */
export function removalSurvivors(node: OoxmlNode, drop?: ReadonlySet<string>): OoxmlNode[] {
  return retainedRangeMarkers(node, {
    ...(drop ? { drop } : {}),
    keepShell: (control) => declaredLockOf(control).wrapper,
  });
}

/** How one wrapper resolves, given the action. */
export function resolutionOf(node: OoxmlElement, action: 'accept' | 'reject'): Resolution {
  switch (node.kind) {
    case 'revisionInsert':
    case 'revisionMoveTo':
      // Accepting keeps the content and drops the wrapper; rejecting takes both.
      return action === 'accept' ? 'unwrap' : 'remove';
    case 'revisionDelete':
    case 'revisionMoveFrom':
      // Accepting removes the content; rejecting restores it, which also turns `w:delText`
      // back into `w:t`.
      return action === 'accept' ? 'remove' : 'restore';
    default:
      return 'remove';
  }
}

function textElementFrom(node: OoxmlElement): OoxmlElement {
  return { ...node, kind: 'text', localName: 't' } as OoxmlElement;
}

/**
 * Undo the deleted forms of run content when a deletion is rejected.
 *
 * `w:delText` is the deleted form of `w:t`, and `w:delInstrText` is the deleted form of
 * `w:instrText` (`EG_RunInnerContent`, §17.3.3.7 / §17.16.23). BOTH have to be inverted.
 * Restoring the text but leaving the instruction in its deleted form outside any `w:del` means
 * consumers stop reading it as an instruction: the field's code is silently lost and the field
 * never updates again.
 */
export function withDeletedTextRestored(node: OoxmlNode): OoxmlNode {
  if (node.kind === 'textValue') return node;
  const children = node.children.map(withDeletedTextRestored);
  const rebuilt = children.some((child, index) => child !== node.children[index])
    ? ({ ...node, children } as OoxmlElement)
    : node;
  if (rebuilt.kind === 'deletedText') return textElementFrom(rebuilt);
  // `w:delInstrText` has no typed kind — it is layout-inert either way — so it is matched by
  // name and renamed in place.
  if (
    rebuilt.kind === 'generic' &&
    rebuilt.namespaceUri === WML_NAMESPACE_URI &&
    rebuilt.localName === 'delInstrText'
  ) {
    return { ...rebuilt, localName: 'instrText' } as OoxmlElement;
  }
  return rebuilt;
}

/**
 * Every node on the path from the part root to one of `targets`, the targets included.
 *
 * A rebuild descends only into these. Every other subtree holds nothing the decision changes,
 * so it is kept as it is, and the rebuild costs the paths it changes instead of the part.
 */
export function rebuildReach(part: OoxmlPart, targets: Iterable<string>): Set<string> {
  const reach = new Set<string>();
  for (const target of targets) {
    let id: string | undefined = target;
    while (id !== undefined && !reach.has(id)) {
      reach.add(id);
      id = parentNodeOf(part, id)?.id;
    }
  }
  return reach;
}

/** Keep aliases the surviving content needs when its revision wrapper disappears. */
export function withRevisionParentBindings(node: OoxmlNode, parent: OoxmlElement): OoxmlNode {
  if (node.kind === 'textValue' || !parent.namespaceBindings.length) return node;
  const own = new Set(node.namespaceBindings.map((binding) => binding.prefix));
  const inherited = parent.namespaceBindings.filter((binding) => !own.has(binding.prefix));
  if (!inherited.length) return node;
  const needed = new Set(
    inherited.filter((binding) => binding.prefix === '').map((binding) => binding.prefix)
  );
  const pending: { node: OoxmlNode; candidates: ReadonlySet<string>; depth: number }[] = [
    { node, candidates: new Set(inherited.map((binding) => binding.prefix)), depth: 0 },
  ];
  let visited = 0;
  while (pending.length && needed.size < inherited.length) {
    const frame = pending.pop()!;
    if (++visited > XML_DEFAULT_MAX_ELEMENTS * 2 + 1 || frame.depth > MAX_XML_DEPTH + 1)
      throw new PackageEditRefusal(
        'Revision namespace traversal exceeds its limit.',
        'resource-limit'
      );
    const current = frame.node;
    if (current.kind === 'textValue') continue;
    const candidates = current.namespaceBindings.length
      ? new Set(
          [...frame.candidates].filter(
            (prefix) => !current.namespaceBindings.some((binding) => binding.prefix === prefix)
          )
        )
      : frame.candidates;
    if (!candidates.size) continue;
    if (current.prefix && candidates.has(current.prefix)) needed.add(current.prefix);
    for (const attr of current.attributes) {
      if (attr.prefix && candidates.has(attr.prefix)) needed.add(attr.prefix);
      const prefixes = isMcPrefixListAttribute(attr, current) ? attr.value.split(/\s+/) : [];
      for (const prefix of candidates)
        if (!needed.has(prefix) && (attr.value.includes(`${prefix}:`) || prefixes.includes(prefix)))
          needed.add(prefix);
    }
    for (const child of current.children)
      pending.push({ node: child, candidates, depth: frame.depth + 1 });
  }
  if (!needed.size) return node;
  return {
    ...node,
    namespaceBindings: [
      ...inherited.filter((binding) => needed.has(binding.prefix)),
      ...node.namespaceBindings,
    ],
  } as OoxmlNode;
}

/** Native revision decisions report bounded rebuild refusals through their result contract. */
export function tryRevisionRebuild(
  run: () => readonly OoxmlNode[]
):
  | { readonly ok: true; readonly nodes: readonly OoxmlNode[] }
  | { readonly ok: false; readonly reason: TreeOpRejection } {
  try {
    return { ok: true, nodes: run() };
  } catch (error) {
    if (isPackageEditRefusal(error)) return { ok: false, reason: error.reason };
    throw error;
  }
}
