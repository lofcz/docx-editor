// The lines that the text of a text art shape stands between or on.
//
// VML numbers the shapes from 136 to 175 (`#_x0000_t136`), and DrawingML names the same ones
// (`a:prstTxWarp`, ST_TextShapeType, ECMA-376 Part 1, 20.1.10.76). A shape with an even count of
// lines stretches its text between the first and the second, the third and the fourth. With an odd
// count each line of text stands on a line of its own.

/** A line from its start to its end, in shares of the box. */
export type TextArtGuide = readonly (readonly [x: number, y: number])[];

const STEPS = 48;

const sampled = (at: (share: number) => readonly [number, number]): TextArtGuide =>
  Array.from({ length: STEPS + 1 }, (_, step) => at(step / STEPS));
const line = (from: number, to = from, left = 0, right = 1): TextArtGuide => [
  [left, from],
  [right, to],
];
const peak = (sides: number, middle: number): TextArtGuide => [
  [0, sides],
  [0.5, middle],
  [1, sides],
];
/** A cubic over the whole width whose control points stand at a third and at two thirds of it. */
const bend = (from: number, first: number, second: number, to: number): TextArtGuide =>
  sampled((t) => {
    const s = 1 - t;
    return [t, s * s * s * from + 3 * s * s * t * first + 3 * s * t * t * second + t * t * t * to];
  });
/** A curve from side to side that reaches `middle` halfway. */
const bow = (sides: number, middle: number): TextArtGuide => {
  const control = sides + ((middle - sides) * 4) / 3;
  return bend(sides, control, control, sides);
};
const dome = (sides: number, middle: number): TextArtGuide =>
  sampled((t) => {
    const angle = Math.PI * t;
    return [(1 - Math.cos(angle)) / 2, sides + (middle - sides) * Math.sin(angle)];
  });
/** Clockwise from an angle in degrees, 0 on the right and 90 at the bottom. */
const arc = (from: number, sweep: number, share = 1, height = 1, centre = 0.5): TextArtGuide =>
  sampled((t) => {
    const angle = ((from + sweep * t) * Math.PI) / 180;
    return [0.5 + (share / 2) * Math.cos(angle), centre + ((share * height) / 2) * Math.sin(angle)];
  });
const waves = (y: number, swing: number, count: number, left: number, right: number) =>
  sampled((t) => {
    const u = (t * count) % 1;
    const s = 1 - u;
    const lift = t === 1 ? 0 : 3 * s * u * (u - s) * swing;
    return [left + (right - left) * t, y + lift];
  });

const turn = (degrees: number): number => ((degrees % 360) + 360) % 360 || 360;
/** From one side over the top to the same height on the other side. */
const over = (from: number, share = 1): TextArtGuide => arc(from, turn(540 - 2 * from), share);
/** The same under the bottom. */
const under = (from: number, share = 1): TextArtGuide => arc(-from, -turn(540 - 2 * from), share);
const round = (from: number, share = 1): TextArtGuide => {
  const start = turn(from);
  return arc(start, 2 * (start > 180 ? 360 - start : 180 - start) || 360, share);
};

type Build = (first: number, second: number) => readonly TextArtGuide[];
interface Shape {
  readonly defaults: readonly [first: number, second: number];
  readonly guides: Build;
  /** The first value is an angle, and the second a share of the radius. */
  readonly turns?: true;
  /** The second value moves the shape from its middle. */
  readonly leans?: true;
}

const shape = (first: number, guides: Build): Shape => ({ defaults: [first, 0], guides });
const turned = (first: number, guides: Build): Shape => ({
  defaults: [first, 0.5],
  guides,
  turns: true,
});
/** Waves above and below, `sign` up or down first, in a box that leans by twice `lean`. */
const waved = (height: number, count: number, sign: 1 | -1): Shape => ({
  defaults: [height, 0],
  leans: true,
  guides: (y, lean) => {
    const swing = (sign * y * 10) / 3;
    const [left, right] = [Math.max(0, -2 * lean), Math.max(0, 2 * lean)];
    return [waves(y, swing, count, left, 1 - right), waves(1 - y, swing, count, right, 1 - left)];
  },
});
/** The lower lines of both curves. */
const curveFoot = (a: number): TextArtGuide => {
  const [ends, control] = [1 - (3 * a) / 8, 1 + a / 8];
  return bend(ends, control, control, ends);
};
const TOP = line(0);
const FOOT = line(1);

/** In the order of the VML numbers. */
const SHAPES: ReadonlyMap<string, Shape> = new Map(
  Object.entries({
    textPlain: shape(0.5, (a) => {
      const width = 2 * Math.min(a, 1 - a);
      return a > 0.5
        ? [line(0, 0, 0, width), line(1, 1, 1 - width, 1)]
        : [line(0, 0, 1 - width, 1), line(1, 1, 0, width)];
    }),
    textStop: shape(0.25, (a) => {
      const cut = (sides: number, middle: number): TextArtGuide => [
        [0, sides],
        [1 / 3, middle],
        [2 / 3, middle],
        [1, sides],
      ];
      return [cut(a, 0), cut(1 - a, 1)];
    }),
    textTriangle: shape(0.5, (a) => [peak(a, 0), FOOT]),
    textTriangleInverted: shape(0.5, (a) => [TOP, peak(a, 1)]),
    textChevron: shape(0.25, (a) => [peak(a, 0), peak(1, 1 - a)]),
    textChevronInverted: shape(0.75, (a) => [peak(0, 1 - a), peak(a, 1)]),
    textRingInside: shape(0.6, (a) => [arc(180, 360, 1, a, a / 2), arc(180, 360, 1, a, 1 - a / 2)]),
    textRingOutside: shape(0.6, (a) => [
      arc(180, -360, 1, a, a / 2),
      arc(180, -360, 1, a, 1 - a / 2),
    ]),
    textArchUp: turned(180, (from) => [over(from)]),
    textArchDown: turned(0, (from) => [under(180 + from)]),
    textCircle: turned(181, (from) => [round(from)]),
    textButton: turned(180, (from) => [over(from), line(0.5), under(from)]),
    textArchUpPour: turned(180, (from, inner) => [over(from), over(from, inner)]),
    textArchDownPour: turned(0, (from, inner) => [under(180 + from, inner), under(180 + from)]),
    textCirclePour: turned(181, (from, inner) => [round(from), round(from, inner)]),
    textButtonPour: turned(180, (from, inner) => {
      const [left, right] = [0.5 - inner / 2, 0.5 + inner / 2];
      return [
        over(from),
        over(from, inner),
        line(0.5 - inner / 4, undefined, left, right),
        line(0.5 + inner / 4, undefined, left, right),
        under(from, inner),
        under(from),
      ];
    }),
    textCurveUp: shape(0.4598, (a) => [bend(a, 1.25 * a, 0.75 * a, 0), curveFoot(a)]),
    textCurveDown: shape(0.4598, (a) => [bend(0, 0.75 * a, 1.25 * a, a), curveFoot(a)]),
    textCascadeUp: shape(0.4444, (a) => [line((1 - a) / 4, 0), line(1, a)]),
    textCascadeDown: shape(0.4444, (a) => [line(0, (1 - a) / 4), line(a, 1)]),
    textWave1: waved(0.125, 1, 1),
    textWave2: waved(0.125, 1, -1),
    textDoubleWave1: waved(0.0625, 2, 1),
    textWave4: waved(0.0625, 2, -1),
    textInflate: shape(0.1875, (a) => [bow(a, 0), bow(1 - a, 1)]),
    textDeflate: shape(0.1875, (a) => [bow(0, a), bow(1, 1 - a)]),
    textInflateBottom: shape(0.6, (a) => [TOP, bow(a, 1)]),
    textDeflateBottom: shape(0.5, (a) => [TOP, bow(1, a)]),
    textInflateTop: shape(0.4, (a) => [bow(a, 0), FOOT]),
    textDeflateTop: shape(0.5, (a) => [bow(0, a), FOOT]),
    textDeflateInflate: shape(0.35, (a) => [TOP, bow(0.45, a - 0.05), bow(0.55, a + 0.05), FOOT]),
    textDeflateInflateDeflate: shape(0.25, (a) => [
      TOP,
      bow(0.3, a - 0.03),
      bow(0.36, a + 0.03),
      bow(0.63, 0.97 - a),
      bow(0.7, 1.03 - a),
      FOOT,
    ]),
    textFadeRight: shape(0.3333, (a) => [line(0, a), line(1, 1 - a)]),
    textFadeLeft: shape(0.3333, (a) => [line(a, 0), line(1 - a, 1)]),
    textFadeUp: shape(0.3333, (a) => [line(0, 0, a, 1 - a), FOOT]),
    textFadeDown: shape(0.3333, (a) => [TOP, line(1, 1, a, 1 - a)]),
    textSlantUp: shape(0.5556, (a) => [line(a, 0), line(1, 1 - a)]),
    textSlantDown: shape(0.4444, (a) => [line(0, 1 - a), line(a, 1)]),
    textCanUp: shape(0.8571, (a) => [dome(1 - a, 0), dome(1, a)]),
    textCanDown: shape(0.1429, (a) => [dome(0, a), dome(1 - a, 1)]),
  })
);

const FIRST_NUMBER = 136;
const NAMES = [...SHAPES.keys()];

function guidesOf(
  name: string,
  adjust: readonly (number | undefined)[],
  read: (value: number, at: 0 | 1, shape: Shape) => number
): readonly TextArtGuide[] | null {
  const own = SHAPES.get(name);
  if (!own) return null;
  const valueAt = (at: 0 | 1): number => {
    const raw = adjust[at];
    const value =
      raw === undefined || !Number.isFinite(raw) ? own.defaults[at] : read(raw, at, own);
    if (own.turns && at === 0) return value;
    return own.leans && at === 1
      ? Math.min(0.25, Math.max(-0.25, value))
      : Math.min(1, Math.max(0, value));
  };
  return own.guides(valueAt(0), valueAt(1));
}

/** Whether a VML shape number is one of a text art shape. */
export const isTextArtNumber = (number: number | undefined): boolean =>
  number !== undefined && NAMES[number - FIRST_NUMBER] !== undefined;

/** The lines of a VML shape number, with the values of its `adj`. Null for any other shape. */
export function legacyTextArtGuides(
  number: number,
  adjust: readonly (number | undefined)[]
): readonly TextArtGuide[] | null {
  const name = NAMES[number - FIRST_NUMBER];
  if (name === undefined) return null;
  return guidesOf(name, adjust, (value, at, { turns, leans }) => {
    if (turns) return at === 0 ? value / 65_536 : value / 10_800;
    return leans && at === 1 ? (value - 10_800) / 21_600 : value / 21_600;
  });
}

/** The lines of a DrawingML text shape, with the values of its `a:avLst`. Null for flat text. */
export function textWarpGuides(
  preset: string,
  adjust: readonly (number | undefined)[]
): readonly TextArtGuide[] | null {
  return guidesOf(preset, adjust, (value, at, { turns }) =>
    turns && at === 0 ? value / 60_000 : value / 100_000
  );
}
