// The shape that a DrawingML text body bends its text into (`a:prstTxWarp`).

import { isElement } from './drawing-projection-walk.ts';
import { findDirectChild } from './drawing-shape-readers.ts';
import { schemaAttributeValue } from './ooxml-drawing-rules.ts';
import { DRAWINGML_MAIN_NAMESPACE_URI, type OoxmlElement } from './ooxml-tree.ts';
import { textWarpGuides, type TextArtGuide } from './text-art-guides.ts';

/** The lines of `a:prstTxWarp` with its adjust values (`a:avLst`, CT_PresetTextShape, 20.1.9.19). */
export function textBodyWarp(
  bodyPr: OoxmlElement | null | undefined
): readonly TextArtGuide[] | null {
  const child = (parent: OoxmlElement | null | undefined, localName: string) =>
    parent
      ? findDirectChild(parent.children, { namespaceUri: DRAWINGML_MAIN_NAMESPACE_URI, localName })
      : null;
  const preset = child(bodyPr, 'prstTxWarp');
  const name = preset ? schemaAttributeValue(preset.attributes, 'prst') : undefined;
  if (!name) return null;
  const adjust: (number | undefined)[] = [];
  for (const guide of child(preset, 'avLst')?.children ?? []) {
    if (!isElement(guide)) continue;
    // The first value is `adj`, or `adj1` where there are two.
    const place = /^adj([12]?)$/.exec(schemaAttributeValue(guide.attributes, 'name') ?? '');
    const value = /^val (-?\d{1,9})$/.exec(schemaAttributeValue(guide.attributes, 'fmla') ?? '');
    if (place && value) adjust[place[1] === '2' ? 1 : 0] = Number(value[1]);
  }
  return textWarpGuides(name, adjust);
}
