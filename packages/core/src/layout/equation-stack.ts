// Structures whose parts stand over each other: limits (`m:limLow`, `m:limUpp`), a fraction
// without a rule, accents (`m:acc`), group characters (`m:groupChr`), and phantoms (`m:phant`).
//
// Accents and group characters are drawn as strokes. They keep the proportions of the default
// math face, stretch to the width of their base, and need no glyph from the installed fonts.

import type { EquationExpression } from '@docx-editor.dev/core/store';
import type {
  EquationGeometry,
  EquationGeometryBase,
  EquationRuleColor,
} from './equation-layout.ts';
import { equationInk } from './equation-ink.ts';
import { box, shifted } from './equation-scripts.ts';
import type { LayoutBox, TextMeasurer } from './semantic-records.ts';

/**
 * One stroke with round ends, relative to its node's box: a line, or a quadratic curve when it
 * has a control point (`cx`, `cy`).
 */
export interface EquationStroke {
  readonly x1: number;
  readonly y1: number;
  readonly x2: number;
  readonly y2: number;
  readonly cx?: number;
  readonly cy?: number;
  /** The width of the line, in points. */
  readonly width: number;
}

/** Parts that stand over each other, with the strokes the structure draws itself. */
export interface EquationStackGeometry extends EquationGeometryBase, EquationRuleColor {
  readonly kind: 'stack';
  /** The part on the baseline first. */
  readonly items: readonly EquationGeometry[];
  readonly strokes: readonly EquationStroke[];
  /** The parts take their space but are not drawn (`m:show`, 22.1.2.96). */
  readonly hidden?: true;
  /**
   * The ink that the parts count for in layout, when a phantom takes some of it away
   * (`m:zeroAsc`, 22.1.2.122; `m:zeroDesc`, 22.1.2.123). The drawn ink can reach further.
   */
  readonly countedInk?: { readonly ascent: number; readonly descent: number };
}

// Metrics in ems of the structure size, from the default math face (2048 font units to the
// em): its math constants, and the bounds of its accent and brace glyphs.
const em = (units: number) => units / 2048;
/** The height of the math axis above the baseline. */
const MATH_AXIS_HEIGHT = em(585);
/** The base height that accents are drawn for. A taller base raises its accent. */
const ACCENT_BASE_HEIGHT = em(976);
/** How far right of its ink centre an italic letter takes an accent, on average. */
const ITALIC_LETTER_SKEW = em(136);
/** The stroke of the overline accent. */
const STROKE = em(106);
/** The dots of the dot, diaeresis, and longer dot accents. */
const DOT = em(236);
/** The least gap between a stretched character and the ink beside it. */
const STRETCH_GAP = em(133);
/** The least rise of text above a stretched character on the baseline. */
const STRETCH_TOP_SHIFT_UP = em(1600);
/** The least drop of text below a stretched character on the baseline. */
const STRETCH_BOTTOM_SHIFT_DOWN = em(1180);
/** A stack without a rule: the numerator rise, the denominator drop, and the least ink gap. */
const STACK_TOP_SHIFT_UP = em(940);
const STACK_BOTTOM_SHIFT_DOWN = em(770);
const STACK_GAP_MIN = em(400);
/** Limits: the least baseline distances from the base ink, and the least ink gap. */
const UPPER_LIMIT_BASELINE_RISE_MIN = em(500);
const LOWER_LIMIT_BASELINE_DROP_MIN = em(1240);
const LIMIT_GAP_MIN = em(133);

/** A part placed at `x` with its baseline `rise` points above the baseline of the structure. */
interface Placed {
  readonly node: EquationGeometry;
  readonly x: number;
  readonly rise: number;
}

/** A stroke whose heights count up from the baseline of the structure. */
type RisingStroke = EquationStroke;

/** The lowest and highest coordinate of a stroke between `from` and `to`, its width included. */
function strokeSpan(from: number, to: number, control: number | undefined, width: number) {
  const values = [from, to];
  if (control !== undefined) {
    // A quadratic curve turns where its derivative is zero, when that is between its ends.
    const share = (from - control) / (from - 2 * control + to);
    if (share > 0 && share < 1)
      values.push((1 - share) ** 2 * from + 2 * share * (1 - share) * control + share ** 2 * to);
  }
  return [Math.min(...values) - width / 2, Math.max(...values) + width / 2] as const;
}

/** The box that a stroke paints, in the space of its coordinates. @internal */
export function equationStrokeBox(stroke: EquationStroke): LayoutBox {
  const [left, right] = strokeSpan(stroke.x1, stroke.x2, stroke.cx, stroke.width);
  const [top, bottom] = strokeSpan(stroke.y1, stroke.y2, stroke.cy, stroke.width);
  return box(left, top, right - left, bottom - top);
}

function stack(
  parts: readonly Placed[],
  strokes: readonly RisingStroke[],
  width: number,
  extra: Partial<Pick<EquationStackGeometry, 'hidden' | 'countedInk' | 'ruleColor'>> = {}
): EquationStackGeometry {
  let ascent = Number.NEGATIVE_INFINITY;
  let descent = Number.NEGATIVE_INFINITY;
  for (const { node, rise } of parts) {
    ascent = Math.max(ascent, rise + node.baseline);
    descent = Math.max(descent, node.box.height - node.baseline - rise);
  }
  for (const stroke of strokes) {
    const [low, high] = strokeSpan(stroke.y1, stroke.y2, stroke.cy, stroke.width);
    ascent = Math.max(ascent, high);
    descent = Math.max(descent, -low);
  }
  const down = (height: number) => ascent - height;
  return Object.freeze({
    kind: 'stack',
    items: Object.freeze(
      parts.map(({ node, x, rise }) => shifted(node, x, ascent - rise - node.baseline))
    ),
    strokes: Object.freeze(
      strokes.map((stroke) =>
        Object.freeze({
          ...stroke,
          y1: down(stroke.y1),
          y2: down(stroke.y2),
          ...(stroke.cy === undefined ? {} : { cy: down(stroke.cy) }),
        })
      )
    ),
    box: box(0, 0, width, ascent + descent),
    baseline: ascent,
    ...extra,
  });
}

/** `m:limLow` (22.1.2.54) and `m:limUpp` (22.1.2.56): the limit is centred on the base. */
export function layoutLimit(
  base: EquationGeometry,
  limit: EquationGeometry,
  position: 'above' | 'below',
  size: number,
  measurer: TextMeasurer
): EquationStackGeometry {
  const ink = equationInk(base, measurer);
  const limitInk = equationInk(limit, measurer);
  const rise =
    position === 'above'
      ? ink.ascent +
        Math.max(UPPER_LIMIT_BASELINE_RISE_MIN * size, LIMIT_GAP_MIN * size + limitInk.descent)
      : -(
          ink.descent +
          Math.max(LOWER_LIMIT_BASELINE_DROP_MIN * size, LIMIT_GAP_MIN * size + limitInk.ascent)
        );
  const width = Math.max(base.box.width, limit.box.width);
  return stack(
    [
      { node: base, x: (width - base.box.width) / 2, rise: 0 },
      { node: limit, x: (width - limit.box.width) / 2, rise },
    ],
    [],
    width
  );
}

/** `m:f` with the `noBar` type (22.1.2.118): two parts over each other without a rule. */
export function layoutUnruledFraction(
  numerator: EquationGeometry,
  denominator: EquationGeometry,
  size: number,
  measurer: TextMeasurer
): EquationStackGeometry {
  let up = STACK_TOP_SHIFT_UP * size;
  let down = STACK_BOTTOM_SHIFT_DOWN * size;
  const gap =
    up -
    equationInk(numerator, measurer).descent +
    down -
    equationInk(denominator, measurer).ascent;
  // Tall parts move apart evenly until their ink keeps the least gap.
  const missing = Math.max(0, STACK_GAP_MIN * size - gap) / 2;
  up += missing;
  down += missing;
  const width = Math.max(numerator.box.width, denominator.box.width);
  return stack(
    [
      { node: numerator, x: (width - numerator.box.width) / 2, rise: up },
      { node: denominator, x: (width - denominator.box.width) / 2, rise: -down },
    ],
    [],
    width
  );
}

type Phantom = Extract<EquationExpression, { readonly kind: 'phantom' }>;

/** `m:phant` (22.1.2.81): the body without its drawing, its width, its ascent, or its descent. */
export function layoutPhantom(
  expression: Phantom,
  body: EquationGeometry,
  measurer: TextMeasurer
): EquationStackGeometry {
  const { zeroAscent, zeroDescent, zeroWidth, show } = expression;
  const ink = equationInk(body, measurer);
  const placed = stack([{ node: body, x: 0, rise: 0 }], [], zeroWidth ? 0 : body.box.width, {
    ...(show ? {} : { hidden: true as const }),
    ...(zeroAscent || zeroDescent
      ? {
          countedInk: Object.freeze({
            ascent: zeroAscent ? 0 : ink.ascent,
            descent: zeroDescent ? 0 : ink.descent,
          }),
        }
      : {}),
  });
  if (!zeroAscent && !zeroDescent) return placed;
  const ascent = zeroAscent ? 0 : placed.baseline;
  const descent = zeroDescent ? 0 : placed.box.height - placed.baseline;
  return Object.freeze({
    ...placed,
    items: Object.freeze([shifted(body, 0, ascent - body.baseline)]),
    box: box(0, 0, placed.box.width, ascent + descent),
    baseline: ascent,
  });
}

/** Draws one character in a rectangle, in font units: the origin is bottom left. */
type Pen = (left: number, bottom: number, right: number, top: number) => readonly RisingStroke[];

/** Strokes through points in font units. A point with a control point is reached on a curve. */
function path(
  points: readonly (readonly [x: number, y: number, cx?: number, cy?: number])[],
  width = STROKE * 2048
): RisingStroke[] {
  return points.slice(1).map(([x2, y2, cx, cy], index) => {
    const [x1, y1] = points[index]!;
    return { x1, y1, x2, y2, width, ...(cx === undefined || cy === undefined ? {} : { cx, cy }) };
  });
}

const HALF = (STROKE * 2048) / 2;
/** A line between two corners inside the rectangle, by the share of its width and height. */
const line =
  (...corners: readonly (readonly [x: number, y: number])[]): Pen =>
  (left, bottom, right, top) =>
    path(
      corners.map(([x, y]) => [
        left + HALF + x * (right - left - 2 * HALF),
        bottom + HALF + y * (top - bottom - 2 * HALF),
      ])
    );
const dots =
  (count: number): Pen =>
  (left, bottom, right, top) =>
    Array.from({ length: count }, (_, index) => {
      const radius = (DOT * 2048) / 2;
      const share = count === 1 ? 0.5 : index / (count - 1);
      const x = left + radius + share * (right - left - 2 * radius);
      const y = (bottom + top) / 2;
      return { x1: x, y1: y, x2: x, y2: y, width: 2 * radius };
    });
const arrow =
  (heads: {
    readonly left?: true;
    readonly right?: true;
    readonly barbs?: 'top' | 'bottom';
  }): Pen =>
  (left, bottom, right, top) => {
    // A harpoon has one barb, so its shaft is on the other side of the rectangle.
    const shaft =
      heads.barbs === 'top'
        ? bottom + HALF
        : heads.barbs === 'bottom'
          ? top - HALF
          : (bottom + top) / 2;
    const reach = Math.max(top - shaft, shaft - bottom) - HALF;
    const strokes = path([
      [left + HALF, shaft],
      [right - HALF, shaft],
    ]);
    for (const [tip, back] of [
      ...(heads.right ? [[right - HALF, -reach] as const] : []),
      ...(heads.left ? [[left + HALF, reach] as const] : []),
    ]) {
      if (heads.barbs !== 'bottom')
        strokes.push(
          ...path([
            [tip + back, shaft + reach],
            [tip, shaft],
          ])
        );
      if (heads.barbs !== 'top')
        strokes.push(
          ...path([
            [tip + back, shaft - reach],
            [tip, shaft],
          ])
        );
    }
    return strokes;
  };
/** Two characters over each other, each in half of the rectangle. */
const pair =
  (upper: Pen, lower: Pen): Pen =>
  (left, bottom, right, top) => {
    const middle = (bottom + top) / 2;
    return [...upper(left, middle, right, top), ...lower(left, bottom, right, middle)];
  };
/** A double shaft with heads that reach past it. */
const doubleArrow =
  (heads: { readonly left?: true; readonly right?: true }): Pen =>
  (left, bottom, right, top) => {
    const middle = (bottom + top) / 2;
    const reach = (top - bottom) / 2 - HALF;
    const gap = reach / 2;
    const strokes: RisingStroke[] = [];
    for (const side of [gap, -gap])
      strokes.push(
        ...path([
          [left + HALF + (heads.left ? gap : 0), middle + side],
          [right - HALF - (heads.right ? gap : 0), middle + side],
        ])
      );
    for (const [tip, back] of [
      ...(heads.right ? [[right - HALF, -reach] as const] : []),
      ...(heads.left ? [[left + HALF, reach] as const] : []),
    ])
      strokes.push(
        ...path([
          [tip + back, middle + reach],
          [tip, middle],
          [tip + back, middle - reach],
        ])
      );
    return strokes;
  };
/** A brace or a parenthesis that opens down, or up when `under` is set. */
const curl =
  (shape: 'brace' | 'parenthesis' | 'bracket', under = false): Pen =>
  (left, bottom, right, top) => {
    const [ends, outer] = under ? [top - HALF, bottom + HALF] : [bottom + HALF, top - HALF];
    const [first, last, middle] = [left + HALF, right - HALF, (left + right) / 2];
    if (shape === 'bracket')
      return path([
        [first, ends],
        [first, outer],
        [last, outer],
        [last, ends],
      ]);
    if (shape === 'parenthesis') {
      const reach = Math.min((last - first) / 2, 2 * Math.abs(outer - ends));
      return path([
        [first, ends],
        [first + reach, outer, first + reach / 4, outer],
        [last - reach, outer],
        [last, ends, last - reach / 4, outer],
      ]);
    }
    const level = (ends + outer) / 2;
    const reach = Math.min((last - first) / 4, Math.abs(outer - ends));
    return path([
      [first, ends],
      [first + reach, level, first, level],
      [middle - reach, level],
      [middle, outer, middle, level],
      [middle + reach, level, middle, level],
      [last - reach, level],
      [last, ends, last, level],
    ]);
  };
const ring: Pen = (left, bottom, right, top) => {
  const [x, y] = [(left + right) / 2, (bottom + top) / 2];
  const radius = (top - bottom) / 2 - HALF;
  const at = (eighths: number, distance: number): [number, number] => [
    x + distance * Math.cos((eighths * Math.PI) / 4),
    y + distance * Math.sin((eighths * Math.PI) / 4),
  ];
  return path(
    Array.from({ length: 9 }, (_, index) => [
      ...at(index, radius),
      ...(index ? at(index - 0.5, radius / Math.cos(Math.PI / 8)) : ([] as number[])),
    ]) as [number, number, number, number][]
  );
};
const breve: Pen = (left, bottom, right, top) =>
  path([
    [left + HALF, top - HALF],
    [right - HALF, top - HALF, (left + right) / 2, 2 * bottom + 2 * HALF - (top - HALF)],
  ]);
const tilde: Pen = (left, bottom, right, top) => {
  const [quarter, middle] = [(right - left) / 4, (left + right) / 2];
  const wave = top - bottom - HALF;
  return path([
    [left + HALF, bottom + HALF],
    [middle, (bottom + top) / 2, left + quarter, bottom + HALF + wave],
    [right - HALF, top - HALF, right - quarter, top - HALF - wave],
  ]);
};

/**
 * An accent of the default math face: its bounds above the baseline, its widths, and its pen.
 * An accent takes the widest of its widths that its base covers. A `stretch` accent also takes
 * the width of a wider base.
 */
interface AccentShape {
  readonly bottom: number;
  readonly top: number;
  readonly widths: readonly number[];
  readonly stretch?: true;
  readonly pen: Pen;
}
const shape = (
  bottom: number,
  top: number,
  widths: readonly number[],
  pen: Pen,
  stretch?: true
): AccentShape => ({ bottom, top, widths, pen, ...(stretch ? { stretch } : {}) });
const HAT_WIDTHS = [573, 831, 1161, 1936, 3700];
const ACCENTS: ReadonlyMap<string, AccentShape> = new Map([
  ['\u0300', shape(1070, 1442, [382], line([0, 1], [1, 0]))],
  ['\u0301', shape(1070, 1442, [382], line([0, 0], [1, 1]))],
  ['\u0302', shape(1070, 1442, HAT_WIDTHS, line([0, 0], [0.5, 1], [1, 0]))],
  ['\u0303', shape(1128, 1366, [662, 801, 1162, 1930, 3696], tilde)],
  ['\u0304', shape(1197, 1303, [741], line([0, 0], [1, 0]))],
  ['\u0305', shape(1197, 1303, [741], line([0, 0], [1, 0]), true)],
  ['\u0306', shape(1114, 1411, [604, 801, 1136], breve)],
  ['\u0307', shape(1155, 1391, [236], dots(1))],
  ['\u0308', shape(1155, 1391, [641], dots(2))],
  ['\u030a', shape(1071, 1472, [453], ring)],
  ['\u030c', shape(1084, 1456, HAT_WIDTHS, line([0, 1], [0.5, 0], [1, 1]))],
  ['\u20d0', shape(1319, 1612, [754], arrow({ left: true, barbs: 'top' }), true)],
  ['\u20d1', shape(1319, 1612, [754], arrow({ right: true, barbs: 'top' }), true)],
  ['\u20d6', shape(1120, 1612, [754], arrow({ left: true }), true)],
  ['\u20d7', shape(1120, 1612, [754], arrow({ right: true }), true)],
  ['\u20db', shape(1205, 1441, [1059], dots(3))],
  ['\u20dc', shape(1205, 1441, [1477], dots(4))],
  ['\u20e1', shape(1120, 1612, [1270], arrow({ left: true, right: true }), true)],
]);

/** A group character: its height, its least width, and its pen. */
interface GroupShape {
  readonly height: number;
  readonly width: number;
  readonly pen: Pen;
}
const arrowShape = (pen: Pen): GroupShape => ({ height: 826, width: 1716, pen });
const GROUP_CHARACTERS: ReadonlyMap<string, GroupShape> = new Map([
  ['⎴', { height: 433, width: 1261, pen: curl('bracket') }],
  ['⎵', { height: 433, width: 1261, pen: curl('bracket', true) }],
  ['⏜', { height: 587, width: 1264, pen: curl('parenthesis') }],
  ['⏝', { height: 587, width: 1264, pen: curl('parenthesis', true) }],
  ['⏞', { height: 638, width: 1264, pen: curl('brace') }],
  ['⏟', { height: 638, width: 1264, pen: curl('brace', true) }],
  ['←', arrowShape(arrow({ left: true }))],
  ['→', arrowShape(arrow({ right: true }))],
  ['↔', arrowShape(arrow({ left: true, right: true }))],
  ['⇐', arrowShape(doubleArrow({ left: true }))],
  ['⇒', arrowShape(doubleArrow({ right: true }))],
  ['⇔', arrowShape(doubleArrow({ left: true, right: true }))],
  ['↼', arrowShape(arrow({ left: true, barbs: 'top' }))],
  ['↽', arrowShape(arrow({ left: true, barbs: 'bottom' }))],
  ['⇀', arrowShape(arrow({ right: true, barbs: 'top' }))],
  ['⇁', arrowShape(arrow({ right: true, barbs: 'bottom' }))],
  ['⇄', arrowShape(pair(arrow({ right: true }), arrow({ left: true })))],
  ['⇆', arrowShape(pair(arrow({ left: true }), arrow({ right: true })))],
  [
    '⇋',
    arrowShape(pair(arrow({ left: true, barbs: 'top' }), arrow({ right: true, barbs: 'bottom' }))),
  ],
  [
    '⇌',
    arrowShape(pair(arrow({ right: true, barbs: 'top' }), arrow({ left: true, barbs: 'bottom' }))),
  ],
  ['─', { height: 106, width: 0, pen: line([0, 0], [1, 0]) }],
]);

/** Strokes in font units at `size`, moved to `x` and `rise`. */
function scaledStrokes(
  strokes: readonly RisingStroke[],
  size: number,
  x: number,
  rise: number
): RisingStroke[] {
  const unit = size / 2048;
  return strokes.map((stroke) => ({
    x1: x + stroke.x1 * unit,
    y1: rise + stroke.y1 * unit,
    x2: x + stroke.x2 * unit,
    y2: rise + stroke.y2 * unit,
    width: stroke.width * unit,
    ...(stroke.cx === undefined || stroke.cy === undefined
      ? {}
      : { cx: x + stroke.cx * unit, cy: rise + stroke.cy * unit }),
  }));
}

/** The one slanted letter that `node` draws, whose top leans to the right of its middle. */
function isSlantedLetter(node: EquationGeometry): boolean {
  if (node.kind === 'row') return node.items.length === 1 && isSlantedLetter(node.items[0]!);
  return (
    node.kind === 'text' &&
    /^\p{L}$/u.test(node.text) &&
    (node.runStyle?.italic === true || /^[\u{1d434}-\u{1d49b}]$/u.test(node.text))
  );
}

/**
 * `m:acc` (22.1.2.1): the mark is centred over the base, and rises with a base taller than
 * lowercase letters. `size` is the structure size.
 */
export function layoutAccent(
  character: string,
  body: EquationGeometry,
  size: number,
  color: EquationRuleColor,
  measurer: TextMeasurer
): EquationStackGeometry {
  const parts = [{ node: body, x: 0, rise: 0 }];
  const accent = ACCENTS.get(character);
  if (!accent) return stack(parts, [], body.box.width, color);
  const base = (body.box.width / size) * 2048;
  const covered = accent.widths.filter((width) => width <= base).at(-1) ?? accent.widths[0]!;
  const width = accent.stretch ? Math.max(covered, base) : covered;
  const drawn = (width / 2048) * size;
  const skew = isSlantedLetter(body) ? ITALIC_LETTER_SKEW * size : 0;
  const rise = Math.max(0, equationInk(body, measurer).ascent - ACCENT_BASE_HEIGHT * size);
  return stack(
    parts,
    scaledStrokes(
      accent.pen(0, accent.bottom, width, accent.top),
      size,
      (body.box.width - drawn) / 2 + skew,
      rise
    ),
    body.box.width,
    color
  );
}

type GroupCharacter = Extract<EquationExpression, { readonly kind: 'groupCharacter' }>;

/** Whether the character itself is on the baseline (`m:vertJc`, 22.1.2.119). */
export function groupCharacterOnBaseline(expression: GroupCharacter): boolean {
  return expression.position === expression.verticalJustification;
}

/**
 * `m:groupChr` (22.1.2.41): the character stretches to the width of the body. The body stays on
 * the baseline and the character goes over or under it, or the character is centred on the math
 * axis and the body goes over or under the character.
 */
export function layoutGroupCharacter(
  expression: GroupCharacter,
  body: EquationGeometry,
  size: number,
  color: EquationRuleColor,
  measurer: TextMeasurer
): EquationStackGeometry {
  const drawn = GROUP_CHARACTERS.get(expression.character);
  if (!drawn) return stack([{ node: body, x: 0, rise: 0 }], [], body.box.width, color);
  const ink = equationInk(body, measurer);
  const onBaseline = groupCharacterOnBaseline(expression);
  // Text over an arrow keeps some of the arrow visible at both ends.
  const wanted = body.box.width + (onBaseline ? 2 * STRETCH_GAP * size : 0);
  const width = Math.max(wanted, (drawn.width / 2048) * size);
  const height = (drawn.height / 2048) * size;
  let bottom: number;
  let rise = 0;
  if (onBaseline) {
    bottom = MATH_AXIS_HEIGHT * size - height / 2;
    rise =
      expression.position === 'bottom'
        ? Math.max(STRETCH_TOP_SHIFT_UP * size, bottom + height + STRETCH_GAP * size + ink.descent)
        : -Math.max(STRETCH_BOTTOM_SHIFT_DOWN * size, STRETCH_GAP * size + ink.ascent - bottom);
  } else {
    bottom =
      expression.position === 'top'
        ? ink.ascent + STRETCH_GAP * size
        : -ink.descent - STRETCH_GAP * size - height;
  }
  return stack(
    [{ node: body, x: (width - body.box.width) / 2, rise }],
    scaledStrokes(drawn.pen(0, 0, (width / size) * 2048, drawn.height), size, 0, bottom),
    width,
    color
  );
}
