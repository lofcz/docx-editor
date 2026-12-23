// The fill, the outline and the shadow of a VML shape, read without refusing anything.

import { legacyGradient } from './legacy-vml-gradient.ts';
import { legacyLineEnds } from './legacy-vml-line-ends.ts';
import { legacyShapeNumber, legacyTemplateOf } from './legacy-vml-outline.ts';
import { legacyDashPattern, legacyTextboxShadow } from './legacy-vml-textbox-stroke.ts';
import {
  attribute as a,
  children,
  color,
  named,
  off,
  points,
  VML,
  vmlFraction,
} from './legacy-vml-values.ts';
import type { OoxmlElement } from './ooxml-tree.ts';

const EMU_PER_POINT = 12_700;
const PICTURE_SHAPE = 75;

export type LegacyInk = ReturnType<typeof legacyInk>;

/** The fill and the outline of a shape. What cannot be read keeps the default of VML. */
export function legacyInk(host: OoxmlElement, node: OoxmlElement) {
  const template = legacyTemplateOf(host, node);
  const own = (name: string) => a(node, name) ?? (template && a(template, name));
  const child = (name: string) => children(node).find((one) => named(one, VML, name));
  const [fill, stroke, path] = [child('fill'), child('stroke'), child('path')];
  const isOn = (flag: string, detail: OoxmlElement | undefined, allowed: string) =>
    !off(own(flag)) && !off(detail && a(detail, 'on')) && !off(path && a(path, allowed));
  const colourOf = (detail: OoxmlElement | undefined, name: string, fallback: string) =>
    color((detail && a(detail, 'color')) ?? own(name), fallback) ?? fallback;
  const opacity = vmlFraction(fill && a(fill, 'opacity')) ?? 1;
  const weight = points((stroke && a(stroke, 'weight')) ?? own('strokeweight') ?? '0.75pt');
  // A picture frame that no one gives a fill or an outline has neither.
  const isFrame = legacyShapeNumber(node) === PICTURE_SHAPE && !template;
  const hex = (value: string): string => value.slice(1).toUpperCase();
  const fillHex =
    isOn('filled', fill, 'fillok') && !(isFrame && own('fillcolor') === undefined)
      ? hex(colourOf(fill, 'fillcolor', '#ffffff'))
      : null;
  return {
    fillHex,
    gradient: fillHex === null ? null : legacyGradient(fill, fillHex),
    fillAlpha: Number.isFinite(opacity) ? Math.min(1, Math.max(0, opacity)) : 1,
    strokeHex:
      isOn('stroked', stroke, 'strokeok') && !(isFrame && own('strokecolor') === undefined)
        ? hex(colourOf(stroke, 'strokecolor', '#000000'))
        : null,
    strokeWidthEmu: Math.round(
      (Number.isFinite(weight) && weight >= 0 ? Math.min(weight, 1000) : 0.75) * EMU_PER_POINT
    ),
    dash: legacyDashPattern(stroke),
    ends: legacyLineEnds(stroke),
    shadow: legacyTextboxShadow(child('shadow')),
  };
}
