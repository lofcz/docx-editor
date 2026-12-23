// The text-box story of a legacy VML shape: `v:textbox` → `w:txbxContent`.
//
// The story is ordinary WML content, and it always shows. This module reads the
// shape chrome, inner margins, turn and text flow; `legacy-vml-textbox-geometry.ts` reads the
// shape's outline and text area. Story layout bounds the content by its own limits. Every value
// read here comes from the file, so each one is bounded or refused before it leaves.

import type { TextboxLegacyFrame, TextboxStoryProjection } from './drawing-shape-projection.ts';
import { WML_NAMESPACE_URI, type OoxmlElement } from './ooxml-tree.ts';
import { legacyTemplateOf } from './legacy-vml-outline.ts';
import { legacyTextboxGeometry } from './legacy-vml-textbox-geometry.ts';
import {
  legacyDashPattern,
  legacyStrokeCap,
  legacyTextboxShadow,
} from './legacy-vml-textbox-stroke.ts';
import {
  attribute as a,
  children,
  color,
  legacyRotationDegrees,
  named,
  numeric,
  off,
  points,
  looseStyleOf,
  VML,
} from './legacy-vml-values.ts';

const EMU_PER_POINT = 12_700;
/** The `v:textbox/@inset` defaults: 0.1 in left and right, 0.05 in top and bottom. */
const DEFAULT_INSET_POINTS = Object.freeze({ left: 7.2, top: 3.6, right: 7.2, bottom: 3.6 });
const MAX_INSET_POINTS = 1000;
const MAX_STROKE_POINTS = 100;

/** A validated `v:textbox` and its story root. */
export interface LegacyTextbox {
  readonly textbox: OoxmlElement;
  readonly content: OoxmlElement;
}

/**
 * The text box of a VML shape: undefined when the shape holds no story. Its text always shows, so
 * nothing on the shape refuses it. What the readers below do not know keeps its default.
 */
export function legacyTextbox(root: OoxmlElement): LegacyTextbox | undefined {
  if (root.localName === 'group') return undefined;
  for (const textbox of children(root)) {
    if (!named(textbox, VML, 'textbox')) continue;
    const content = children(textbox).find((one) => named(one, WML_NAMESPACE_URI, 'txbxContent'));
    if (content) return Object.freeze({ textbox, content });
  }
  return undefined;
}

/** One `inset` component in points; the default when empty or malformed. */
function insetPoints(raw: string | undefined, fallback: number): number {
  const value = raw?.trim();
  if (!value) return fallback;
  const parsed = points(value);
  return Number.isFinite(parsed) ? Math.min(MAX_INSET_POINTS, Math.max(0, parsed)) : fallback;
}

/** `v-text-anchor` on the shape style, collapsed to the three renderable positions. */
function verticalAnchor(value: string | undefined): TextboxStoryProjection['verticalAnchor'] {
  if (value?.startsWith('middle')) return 'center';
  if (value?.startsWith('bottom')) return 'bottom';
  return 'top';
}

const hex = (value: string | null) => (value ? value.slice(1).toUpperCase() : null);

/** The text flow a validated `v:textbox` style names. */
function textFlow(style: ReadonlyMap<string, string>): TextboxLegacyFrame['flow'] {
  const flow = style.get('layout-flow');
  if (flow !== 'vertical' && flow !== 'vertical-ideographic') return 'horizontal';
  return style.get('mso-layout-flow-alt') === 'bottom-to-top' ? 'verticalBottomToTop' : 'vertical';
}

/** `flip` on the shape style: `x`, `y`, or both, in either order. */
function flipOf(raw: string | undefined): { x: boolean; y: boolean } {
  const parts = (raw ?? '').trim().toLowerCase().split(/\s+/);
  return { x: parts.includes('x'), y: parts.includes('y') };
}

/**
 * The story projection of a validated VML text box. `style` is the shape's validated style,
 * `host` the `w:pict` that holds the shape and any template it names, and `width`×`height`
 * the shape box in points.
 *
 * The chrome is the shape's solid fill and outline, with its dash pattern and shadow.
 * Decorations outside that subset, such as a gradient or a perspective shadow, keep the box and
 * its text and paint the solid base colors.
 */
export function legacyTextboxStory(
  root: OoxmlElement,
  box: LegacyTextbox,
  style: ReadonlyMap<string, string>,
  host: OoxmlElement,
  width: number,
  height: number
): TextboxStoryProjection {
  // An explicit inset applies in either inset mode; without one the defaults apply.
  const parts = (a(box.textbox, 'inset') ?? '').split(',');
  const left = insetPoints(parts[0], DEFAULT_INSET_POINTS.left),
    top = insetPoints(parts[1], DEFAULT_INSET_POINTS.top),
    right = insetPoints(parts[2], DEFAULT_INSET_POINTS.right),
    bottom = insetPoints(parts[3], DEFAULT_INSET_POINTS.bottom);

  const list = children(root);
  // A shape takes its outline and fill switches, outline colour and weight from its template
  // when it writes none of its own; the template's fill colour and child elements do not carry.
  const template = legacyTemplateOf(host, root);
  const own = (name: string) => a(root, name) ?? (template ? a(template, name) : undefined);
  const fillNode = list.find((child) => named(child, VML, 'fill'));
  const strokeNode = list.find((child) => named(child, VML, 'stroke'));
  // A fully transparent fill paints nothing. Opacity is a fraction or a 16.16 fixed value.
  const opacity = fillNode ? a(fillNode, 'opacity')?.trim() : undefined;
  const clear =
    opacity !== undefined &&
    (opacity.endsWith('f') ? numeric(opacity.slice(0, -1)) : numeric(opacity)) === 0;
  // A path that is not filled or not stroked paints no fill or outline, whatever the shape says.
  const pathNode = list.find((child) => named(child, VML, 'path'));
  const filled = !(
    off(own('filled')) ||
    (fillNode && off(a(fillNode, 'on'))) ||
    clear ||
    (pathNode && off(a(pathNode, 'fillok')))
  );
  const fill = filled
    ? (color(
        fillNode ? (a(fillNode, 'color') ?? a(root, 'fillcolor')) : a(root, 'fillcolor'),
        'white'
      ) ?? '#ffffff')
    : null;
  const stroked = !(
    off(own('stroked')) ||
    (strokeNode && off(a(strokeNode, 'on'))) ||
    (pathNode && off(a(pathNode, 'strokeok')))
  );
  const stroke = stroked
    ? (color(
        strokeNode ? (a(strokeNode, 'color') ?? own('strokecolor')) : own('strokecolor'),
        'black'
      ) ?? '#000000')
    : null;
  const weight = points(
    (strokeNode ? a(strokeNode, 'weight') : undefined) ?? own('strokeweight') ?? '0.75pt'
  );
  const strokeWidth =
    Number.isFinite(weight) && weight >= 0 && weight <= MAX_STROKE_POINTS ? weight : 0.75;
  const textboxStyle = looseStyleOf(box.textbox);
  const fitStyle = textboxStyle.get('mso-fit-shape-to-text');
  // The shape style carries the wrap mode; a text box style that repeats it agrees.
  const noWrap = (textboxStyle.get('mso-wrap-style') ?? style.get('mso-wrap-style')) === 'none';
  const dash = legacyDashPattern(strokeNode);
  const cap = legacyStrokeCap(strokeNode);
  const shadow = legacyTextboxShadow(list.find((child) => named(child, VML, 'shadow')));
  const turn = legacyRotationDegrees(style.get('rotation'));
  const rotationDegrees = Number.isFinite(turn) ? turn : 0;
  const flip = flipOf(style.get('flip'));
  const measured = legacyTextboxGeometry(host, root, width, height, flip);
  // A path that is not stroked hides the outline, and its text keeps the half-width inset the
  // outline would give it.
  const hiddenHalf =
    pathNode &&
    off(a(pathNode, 'strokeok')) &&
    !off(own('stroked')) &&
    !(strokeNode && off(a(strokeNode, 'on')))
      ? Math.round((strokeWidth / 2) * EMU_PER_POINT)
      : 0;
  const geometry = hiddenHalf
    ? Object.freeze({
        ...measured,
        textAreaEmu: Object.freeze({
          top: measured.textAreaEmu.top + hiddenHalf,
          right: measured.textAreaEmu.right + hiddenHalf,
          bottom: measured.textAreaEmu.bottom + hiddenHalf,
          left: measured.textAreaEmu.left + hiddenHalf,
        }),
      })
    : measured;
  // An inset pen is a shape or an outline setting; the outline's wins.
  const pen = (strokeNode ? a(strokeNode, 'insetpen') : undefined) ?? a(root, 'insetpen');
  const insetPen = pen !== undefined && !off(pen);
  const turns = textboxStyle.get('mso-rotate-with-shape');
  const flow = textFlow(textboxStyle);
  const textArea = geometry.textAreaEmu;
  const framed =
    geometry.textHidden === true ||
    geometry.outline !== null ||
    rotationDegrees !== 0 ||
    flow !== 'horizontal' ||
    Object.values(textArea).some((edge) => edge !== 0);
  const legacyFrame: TextboxLegacyFrame | null = framed
    ? Object.freeze({
        textAreaEmu: textArea,
        outline: geometry.outline,
        rotationDegrees,
        textTurnsWithShape: turns !== undefined && !off(turns),
        flow,
        ...(geometry.textHidden ? { textHidden: true as const } : {}),
        ...(geometry.textAreaRule ? { textAreaRule: geometry.textAreaRule } : {}),
      })
    : null;
  // The box where the text goes on, by the id of its shape.
  const [name, next] = [a(root, 'id'), textboxStyle.get('mso-next-textbox')];
  return Object.freeze({
    contentNodeId: box.content.id,
    content: box.content,
    insetsEmu: Object.freeze({
      top: Math.round(top * EMU_PER_POINT),
      right: Math.round(right * EMU_PER_POINT),
      bottom: Math.round(bottom * EMU_PER_POINT),
      left: Math.round(left * EMU_PER_POINT),
    }),
    verticalAnchor: verticalAnchor(style.get('v-text-anchor')),
    autofit: fitStyle !== undefined && !off(fitStyle) ? 'shape' : 'none',
    ...(noWrap ? { noWrap: true as const } : {}),
    // An untyped shape with no path paints nothing: no fill, outline, shadow or text.
    fillHex: geometry.invisible ? null : hex(fill),
    strokeHex: stroke && strokeWidth > 0 && !geometry.invisible ? hex(stroke) : null,
    strokeWidthEmu: stroke && strokeWidth > 0 ? Math.round(strokeWidth * EMU_PER_POINT) : 0,
    ...(legacyFrame ? { legacyFrame } : {}),
    ...(insetPen ? { strokeInset: true as const } : { strokeCentered: true as const }),
    ...(fitStyle !== undefined && !off(fitStyle) ? { fitHeightToText: true as const } : {}),
    ...(dash && stroke && strokeWidth > 0 ? { strokeDash: dash } : {}),
    ...(cap && stroke && strokeWidth > 0 ? { strokeCap: cap } : {}),
    ...(shadow && !geometry.invisible ? { shadow } : {}),
    ...(name ? { link: { name: `#${name}`, ...(next ? { next } : {}) } } : {}),
  });
}

/**
 * The room the outline of an inline VML text box takes on its line, past its box.
 *
 * ECMA-376 does not define this room (`v:stroke`, `strokeweight`; Part 4, 19.1.2.21). The
 * editor reserves it in whole points: the weight rounds to a point count, the left and top
 * sides take the smaller half and the right and bottom sides take the rest. A 1pt outline reserves a point at the right and
 * the bottom only; a 6pt outline reserves 3pt on each side.
 */
export function legacyInlineOutlineRoom(
  story: Pick<TextboxStoryProjection, 'strokeHex' | 'strokeWidthEmu'> | null
): Readonly<{ top: number; right: number; bottom: number; left: number }> {
  const points = story && story.strokeHex !== null ? Math.round(story.strokeWidthEmu / 12_700) : 0;
  const [near, far] = [Math.floor(points / 2) * 12_700, Math.ceil(points / 2) * 12_700];
  return Object.freeze({ top: near, right: far, bottom: far, left: near });
}
