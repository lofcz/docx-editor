import type { SemanticTableCell } from './semantic-table.ts';
import { layoutTokenNames } from './token-names.ts';

const mapsAsEntries = (_key: string, value: unknown) => (value instanceof Map ? [...value] : value);

/**
 * A short name for the content of a value object, read once per object. File-controlled property
 * text can run to kilobytes, and the token joins every paragraph's cache key.
 */
const valueNames = new WeakMap<object, string>();
export function valueName(value: object | undefined): string {
  if (!value) return '';
  let name = valueNames.get(value);
  if (name === undefined) {
    name = layoutTokenNames.of(JSON.stringify(value, mapsAsEntries));
    valueNames.set(value, name);
  }
  return name;
}

/**
 * A table style's cell formatting, by content. A structure read builds new formatting objects
 * for every cell, so identity would miss the cache on every edit of a styled table.
 */
const cellStyleKeys = new WeakMap<object, string>();
export function cellStyleKey(style: SemanticTableCell['styleFormatting'] | undefined): string {
  if (!style) return '';
  let key = cellStyleKeys.get(style);
  if (key === undefined) {
    key = JSON.stringify([style.paragraphProperties, style.runProperties]);
    cellStyleKeys.set(style, key);
  }
  return key;
}
