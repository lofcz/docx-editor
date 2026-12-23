// The built-in styles that a fragment without a styles part names.
//
// Projected HTML states a role, such as "heading 1", and carries no definitions. The role
// belongs to the document it lands in: the document's own style of that id or name gives the
// look, as in a paste between documents with the same style. A document without the style gets
// the built-in definition.

import { builtInStyleXml } from '../package/blank-document.ts';
import { ensureHyperlinkStyle, hyperlinkStyleFor } from '../package/hyperlink-style-edit.ts';
import type { OoxmlPackage } from '../package/ooxml-package.ts';
import {
  readOoxmlPart,
  WML_NAMESPACE_URI,
  type OoxmlElement,
  type OoxmlNode,
} from '../package/ooxml-tree.ts';
import {
  defaultParagraphStyleIdIn,
  isElementNode,
  isWml,
  walkAll,
  type StylesInfo,
} from './clipboard-fragment-defaults.ts';
import { attributeValueOf } from './tree-op-nodes.ts';

/**
 * The standard `w:name` of the built-in paragraph styles, by standard `w:styleId`. Word writes
 * the name in English in every language and localizes only the id (`Nadpis1`, `berschrift1`).
 */
const BUILT_IN_NAMES: ReadonlyMap<string, string> = new Map([
  ...Array.from({ length: 9 }, (_, at): [string, string] => [
    `Heading${at + 1}`,
    `heading ${at + 1}`,
  ]),
  ...Array.from({ length: 9 }, (_, at): [string, string] => [`TOC${at + 1}`, `toc ${at + 1}`]),
  ['ListParagraph', 'list paragraph'],
  ['Title', 'title'],
  ['Subtitle', 'subtitle'],
  ['Caption', 'caption'],
  ['Quote', 'quote'],
  ['IntenseQuote', 'intense quote'],
  ['BodyText', 'body text'],
  ['FootnoteText', 'footnote text'],
  ['TOCHeading', 'toc heading'],
]);

export interface BuiltInStylePlan {
  /** Standard style id to the style id of the document. */
  readonly ids: ReadonlyMap<string, string>;
  /** Definitions to add to the document. */
  readonly definitions: readonly OoxmlElement[];
  /** The edit that defines the hyperlink style, when the document has none. */
  readonly hyperlink: ((pkg: OoxmlPackage) => OoxmlPackage) | null;
}

function paragraphStyleIdsByName(styles: StylesInfo): ReadonlyMap<string, string> {
  const ids = new Map<string, string>();
  for (const style of styles.styles) {
    if (attributeValueOf(style, 'type') !== 'paragraph') continue;
    const id = attributeValueOf(style, 'styleId');
    const name = style.children.find((child) => isWml(child, 'name'));
    const value = name && attributeValueOf(name, 'val')?.trim().toLowerCase();
    if (id && value && !ids.has(value)) ids.set(value, id);
  }
  return ids;
}

/** Find, or plan to add, the styles that `blocks` name by their standard ids. */
export function planBuiltInStyles(
  blocks: readonly OoxmlNode[],
  target: OoxmlPackage,
  targetStyles: StylesInfo
): BuiltInStylePlan {
  const named = new Set<string>();
  let linked = false;
  walkAll(blocks, (node) => {
    if (isWml(node, 'pStyle')) {
      const id = attributeValueOf(node, 'val');
      if (id) named.add(id);
    } else if (isWml(node, 'rStyle') && attributeValueOf(node, 'val') === 'Hyperlink') {
      linked = true;
    }
  });
  const ids = new Map<string, string>();
  const definitions: string[] = [];
  const byName = named.size > 0 ? paragraphStyleIdsByName(targetStyles) : null;
  for (const id of named) {
    if (targetStyles.byId.has(id)) continue;
    const name = BUILT_IN_NAMES.get(id);
    const own = name === undefined ? undefined : byName!.get(name);
    if (own !== undefined) ids.set(id, own);
    else {
      const definition = builtInStyleXml(id);
      if (definition !== null) definitions.push(definition);
    }
  }
  if (definitions.length > 0) {
    // The definitions build on the base style of the document, whatever its id is.
    const base = defaultParagraphStyleIdIn(targetStyles);
    if (base !== undefined && base !== 'Normal') ids.set('Normal', base);
  }
  let hyperlink: BuiltInStylePlan['hyperlink'] = null;
  if (linked) {
    const link = hyperlinkStyleFor(target);
    if (link.styleId !== null) {
      ids.set('Hyperlink', link.styleId);
      hyperlink = link.edit && ensureHyperlinkStyle(link.styleId);
    }
  }
  return { ids, definitions: definitionElements(definitions), hyperlink };
}

function definitionElements(definitions: readonly string[]): readonly OoxmlElement[] {
  if (definitions.length === 0) return [];
  const read = readOoxmlPart(
    `<w:styles xmlns:w="${WML_NAMESPACE_URI}">${definitions.join('')}</w:styles>`,
    { name: '/word/styles.xml', contentType: 'application/xml' }
  );
  return read.ok
    ? read.part.root.children.flatMap((child) => (isElementNode(child) ? [child] : []))
    : [];
}
