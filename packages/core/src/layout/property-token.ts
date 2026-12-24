import type { OoxmlProperty } from '../store/store/tree-op-types.ts';

/**
 * Serialize a property list stably: element order matters, attribute order does not.
 *
 * Boundaries are NUL-framed because attribute VALUES carry file-derived text (marker
 * `w:lvlText`, resolved REF results). A printable join would let a crafted value spell out
 * another property's serialization, and two different property lists would alias to one
 * cache key. XML text cannot carry U+0000, so no file-derived value can forge a boundary.
 */
export function propertiesToken(properties: readonly OoxmlProperty[]): string {
  // Join once. Large tables rebuild these tokens even when the paragraph break stays cached.
  const parts = new Array<string>(properties.length);
  for (let index = 0; index < properties.length; index += 1)
    parts[index] = propertyToken(properties[index]!);
  return parts.join('\0;');
}

/**
 * The part of one property. Paragraphs share the properties of their styles and their runs, and
 * a property never changes, so its text is made once and goes with it.
 */
const propertyTokens = new WeakMap<OoxmlProperty, string>();

function propertyToken(property: OoxmlProperty): string {
  let token = propertyTokens.get(property);
  if (token === undefined) {
    token = `${property.localName}(\0`;
    let separator = '';
    for (const name of Object.keys(property.attributes ?? {}).sort()) {
      token += `${separator}${name}=${property.attributes![name]!}`;
      separator = '\0,';
    }
    token += '\0)';
    propertyTokens.set(property, token);
  }
  return token;
}
