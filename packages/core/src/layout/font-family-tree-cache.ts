import { ChildNames } from '../store/package/child-edits.ts';
import type { OoxmlElement } from '../store/package/ooxml-tree.ts';
import { keepsSubtreeMemo } from '../store/package/subtree-memo-policy.ts';

interface Scope {
  readonly key: string;
}
interface Entry {
  readonly key: string;
  readonly families: readonly string[];
}
// Avoid retaining large unions at every ancestor of a font-diverse document.
const MAX_CACHED_FAMILIES = 256;
/** An edit makes a node anew whose other children stand. This many are not asked again. */
const WIDE = 64;
/** Contexts that the children of wide nodes were read in. More than a few come with new styles. */
const MAX_WIDE_CONTEXTS = 32;
/** Most subtrees name no family; their entries share this answer. */
const NO_FAMILIES: readonly string[] = Object.freeze([]);

interface Discovery<C> {
  readonly families?: readonly string[];
  /** Omit to visit the node's own children without copying them. */
  readonly children?: readonly { node: OoxmlElement; context: C }[];
  readonly childContext?: C;
}

/**
 * Reuse font discoveries on immutable subtrees. A scan usually finds no family in
 * w:rPr (CT_RPr, ECMA-376 Part 1, 17.3.2.28) or its descendants. Walk the original
 * child arrays and allocate a set only for subtrees that contribute a family.
 */
export function createFontFamilyTreeCache<C extends Scope>(
  inspect: (node: OoxmlElement, context: C) => Discovery<C> | undefined,
  reverse = false
): (roots: readonly OoxmlElement[], context: C) => readonly string[] {
  const cache = new WeakMap<OoxmlElement, Entry>();
  type Frame = {
    node: OoxmlElement;
    context: C;
    discovery?: Discovery<C>;
    next: number;
    found?: Set<string>;
  };
  const wide = new Map<string, ChildNames>();
  /** The families of the children of a wide node, carried over an edit. */
  const wideChildren = (context: C): ChildNames => {
    let names = wide.get(context.key);
    if (!names) {
      if (wide.size >= MAX_WIDE_CONTEXTS) wide.clear();
      names = new ChildNames(
        (child) => (child.kind === 'textValue' ? NO_FAMILIES : scan([child], context)),
        reverse
      );
      wide.set(context.key, names);
    }
    return names;
  };
  const scan = (roots: readonly OoxmlElement[], context: C): readonly string[] => {
    const stack: Frame[] = [];
    const families = new Set<string>();
    const add = (values: readonly string[]): void => {
      if (!values.length) return;
      const parent = stack[stack.length - 1];
      const target = parent ? (parent.found ??= new Set()) : families;
      for (const value of values) target.add(value);
    };
    const enter = (node: OoxmlElement, context: C): void => {
      const cached = cache.get(node);
      if (cached?.key === context.key) {
        add(cached.families);
        return;
      }
      const discovery = inspect(node, context);
      if (!(discovery?.children ?? node.children).length) {
        const found = discovery?.families ?? NO_FAMILIES;
        if (discovery?.children && found.length <= MAX_CACHED_FAMILIES && keepsSubtreeMemo(node))
          cache.set(node, { key: context.key, families: found });
        add(found);
        return;
      }
      if (!discovery?.children && node.children.length >= WIDE) {
        const children = wideChildren(discovery?.childContext ?? context).of(node.children);
        const own = discovery?.families;
        const found = own?.length ? [...new Set([...own, ...children])] : children;
        if (found.length <= MAX_CACHED_FAMILIES)
          cache.set(node, { key: context.key, families: found });
        add(found);
        return;
      }
      stack.push({ node, context, discovery, next: 0 });
      if (discovery?.families) add(discovery.families);
    };
    for (const root of roots) {
      enter(root, context);
      while (stack.length) {
        const frame = stack[stack.length - 1]!;
        const children = frame.discovery?.children;
        const count = children?.length ?? frame.node.children.length;
        if (frame.next < count) {
          const i = reverse ? count - 1 - frame.next : frame.next;
          frame.next++;
          if (children) {
            const child = children[i]!;
            enter(child.node, child.context);
          } else {
            const child = frame.node.children[i]!;
            if (child.kind !== 'textValue')
              enter(child, frame.discovery?.childContext ?? frame.context);
          }
          continue;
        }
        stack.pop();
        const found = frame.found ? [...frame.found] : NO_FAMILIES;
        if (found.length <= MAX_CACHED_FAMILIES && keepsSubtreeMemo(frame.node))
          cache.set(frame.node, { key: frame.context.key, families: found });
        add(found);
      }
    }
    return [...families];
  };
  return scan;
}
