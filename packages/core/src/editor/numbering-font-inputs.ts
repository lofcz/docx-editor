import {
  NESTED_PARAGRAPH,
  paragraphContentFlags,
} from '../store/package/paragraph-content-flags.ts';
import type { OoxmlElement } from '../store/package/ooxml-tree.ts';
import { createFontFamilyTreeCache } from '../layout/font-family-tree-cache.ts';

/** Properties (CT_PPrBase, ECMA-376 Part 1, 17.3.1) that place a paragraph and name no face. */
const PLACE_ONLY = new Set([
  'spacing',
  'ind',
  'jc',
  'tabs',
  'keepNext',
  'keepLines',
  'widowControl',
  'pBdr',
  'shd',
  'contextualSpacing',
]);

/** A paragraph without properties of its own. */
const DEFAULT_PARAGRAPH = '[]';

const inputs = new WeakMap<OoxmlElement, string>();
/** What a marker reads of w:pPr. Paragraphs that say the same are one input. */
function inputOf(properties: OoxmlElement): string {
  let input = inputs.get(properties);
  if (input === undefined) {
    const own = properties.children.filter(
      (child) => child.kind === 'textValue' || !PLACE_ONLY.has(child.localName)
    );
    input = JSON.stringify(own, (key, value: unknown) => (key === 'id' ? undefined : value));
    inputs.set(properties, input);
  }
  return input;
}

const scan = createFontFamilyTreeCache((node) => {
  if (node.kind === 'paragraphProperties') return { families: [inputOf(node)], children: [] };
  if (node.kind !== 'paragraph') return;
  const props = node.children.find((child) => child.kind === 'paragraphProperties');
  if (!(paragraphContentFlags(node) & NESTED_PARAGRAPH))
    return { families: [props ? inputOf(props) : DEFAULT_PARAGRAPH], children: [] };
  if (!props) return { families: [DEFAULT_PARAGRAPH] };
});

/** Marker faces depend on paragraph properties and global definitions, not text or counters. */
export function numberingFontInputs(roots: readonly OoxmlElement[]): readonly string[] {
  return scan(roots, { key: '' });
}
