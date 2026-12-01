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
/** Most subtrees name no family; their entries share this answer. */
const NO_FAMILIES: readonly string[] = Object.freeze([]);
const NO_CHILDREN: readonly { node: OoxmlElement; context: never }[] = Object.freeze([]);

/** Reuse font discoveries on immutable subtrees; edits only revisit their ancestors. */
export function createFontFamilyTreeCache<C extends Scope>(
  inspect: (
    node: OoxmlElement,
    context: C
  ) => {
    readonly families?: readonly string[];
    readonly children: readonly { node: OoxmlElement; context: C }[];
  }
): (roots: readonly OoxmlElement[], context: C) => readonly string[] {
  const cache = new WeakMap<OoxmlElement, Entry>();
  return (roots, context) => {
    type Frame = {
      node: OoxmlElement;
      context: C;
      children?: readonly { node: OoxmlElement; context: C }[];
      next: number;
      found?: Set<string>;
    };
    const families = new Set<string>();
    for (let r = 0; r < roots.length; r += 1) {
      const stack: Frame[] = [{ node: roots[r]!, context, next: 0 }];
      const finish = (found: readonly string[]): void => {
        stack.pop();
        if (found.length === 0) return;
        const parent = stack.length > 0 ? stack[stack.length - 1]! : undefined;
        let target: Set<string>;
        if (parent) {
          target = parent.found ?? (parent.found = new Set());
        } else {
          target = families;
        }
        for (let i = 0; i < found.length; i += 1) target.add(found[i]!);
      };
      while (stack.length) {
        const frame = stack[stack.length - 1]!;
        const cached = cache.get(frame.node);
        if (cached !== undefined && cached.key === frame.context.key) {
          finish(cached.families);
          continue;
        }
        if (frame.children === undefined) {
          const result = inspect(frame.node, frame.context);
          frame.children = result.children;
          if (result.families && result.families.length > 0) {
            frame.found = new Set(result.families);
          }
        }
        if (frame.next < frame.children.length) {
          const child = frame.children[frame.next++]!;
          stack.push({ node: child.node, context: child.context, next: 0 });
          continue;
        }
        const found =
          frame.found === undefined || frame.found.size === 0 ? NO_FAMILIES : [...frame.found];
        // A node of leaves answers again from them in a few steps. Keeping an entry for every
        // property element held hundreds of megabytes on a long document.
        if (found.length <= MAX_CACHED_FAMILIES && keepsSubtreeMemo(frame.node))
          cache.set(frame.node, { key: frame.context.key, families: found });
        else cache.delete(frame.node);
        finish(found);
      }
    }
    return [...families];
  };
}

export function fontScanChildren<C>(
  node: OoxmlElement,
  context: C
): readonly { node: OoxmlElement; context: C }[] {
  const src = node.children;
  const len = src.length;
  if (len === 0) return NO_CHILDREN;
  let out: { node: OoxmlElement; context: C }[] | null = null;
  for (let i = 0; i < len; i += 1) {
    const child = src[i]!;
    if (child.kind === 'textValue') continue;
    (out ??= []).push({ node: child as OoxmlElement, context });
  }
  return out ?? NO_CHILDREN;
}

export function fontScanChildrenReversed<C>(
  node: OoxmlElement,
  context: C
): readonly { node: OoxmlElement; context: C }[] {
  const src = node.children;
  const len = src.length;
  if (len === 0) return NO_CHILDREN;
  let out: { node: OoxmlElement; context: C }[] | null = null;
  for (let i = len - 1; i >= 0; i -= 1) {
    const child = src[i]!;
    if (child.kind === 'textValue') continue;
    (out ??= []).push({ node: child as OoxmlElement, context });
  }
  return out ?? NO_CHILDREN;
}
