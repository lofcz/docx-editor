// The way up from a node agrees with a search down through the paragraph.

import { expect, test } from 'bun:test';
import { directParentOf, holdersIn, isInside } from '../store/paragraph-holders.ts';
import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';

const element = (id: string, children: readonly OoxmlNode[]): OoxmlElement =>
  ({ id, kind: 'generic', localName: 'x', children }) as never;
const text = (id: string): OoxmlNode => ({ id, kind: 'textValue', value: id }) as never;

const holds = (node: OoxmlNode, id: string): boolean =>
  node.id === id || (node.kind !== 'textValue' && node.children.some((child) => holds(child, id)));

test('holders, direct parents and containment', () => {
  const inner = element('inner', [element('run', [text('t1')]), element('run2', [text('t2')])]);
  const paragraph = element('p', [element('props', []), inner, element('run3', [text('t3')])]);
  const nodes: OoxmlNode[] = [paragraph];
  for (const node of nodes) if (node.kind !== 'textValue') nodes.push(...node.children);
  expect(holdersIn(paragraph).size).toBe(nodes.length - 1);
  for (const { id } of nodes) {
    expect(directParentOf(paragraph, id)).toBe(
      (nodes.find((at) => at.kind !== 'textValue' && at.children.some((c) => c.id === id)) ??
        null) as never
    );
    for (const container of nodes)
      expect(isInside(paragraph, container, id)).toBe(holds(container, id));
  }
  expect(isInside(paragraph, inner, 'elsewhere')).toBe(false);
});
