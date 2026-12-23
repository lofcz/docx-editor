// Text art as shapes: the glyphs of each line, stretched between the lines of its shape or standing
// on them (`text-art-guides.ts`), with the fill, the outline and the shadow of the shape.
//
// ECMA-376 does not say how a text path stretches its text. This is what Word is known to do: the
// longest line fills the width, all lines together the height, and the ink takes the whole room.

import { freezeVectorShapeComponent } from '../store/package/drawing-vector-freeze.ts';
import { gradientMeanColor, placeGradient } from '../store/package/drawing-gradient.ts';
import type { LegacyTextArtProjection } from '../store/package/legacy-vml-text-art.ts';
import type { TextArtGuide } from '../store/package/text-art-guides.ts';
import type { TextArtLayout, TextArtOutline } from '../store/package/text-art-layout-hook.ts';

const EMU_PER_POINT = 12_700;
/** The parts of a curve, and the longest straight part in shares of the width of the text. */
const CURVE_STEPS = 8;
export const LONGEST_STEP = 1 / 40;

export type Point = readonly [x: number, y: number];
type Placer = (point: Point) => Point;
/** Ways of the pen that end where they start. */
export type Rings = readonly (readonly Point[])[];

/** A line of text before it is bent, in points. */
export interface ArtLine {
  /** The glyphs of each look, on a baseline at 0. */
  readonly parts: readonly Rings[];
  /** Null for a line without glyphs, which only takes its room. */
  readonly ink: TextArtOutline['ink'] | null;
  readonly baseline: number;
}
type InkedLine = ArtLine & { readonly ink: TextArtOutline['ink'] };
export const isInked = <Line extends ArtLine>(line: Line): line is Line & Pick<InkedLine, 'ink'> =>
  line.ink !== null;

const mix = ([ax, ay]: Point, [bx, by]: Point, share: number): Point => [
  ax + (bx - ax) * share,
  ay + (by - ay) * share,
];

/** The rings of path data with `M`, `L`, `Q`, `C` and `Z`. A long straight part gets points between. */
export function ringsOf(path: string, longest: number): Rings {
  const rings: Point[][] = [];
  let ring: Point[] = [];
  const lineTo = (to: Point): void => {
    const from = ring[ring.length - 1];
    if (!from) return;
    const steps = Math.max(1, Math.ceil(Math.hypot(to[0] - from[0], to[1] - from[1]) / longest));
    for (let step = 1; step <= steps; step += 1) ring.push(mix(from, to, step / steps));
  };
  const curveTo = (controls: readonly Point[]): void => {
    const from = ring[ring.length - 1];
    if (!from) return;
    for (let step = 1; step <= CURVE_STEPS; step += 1) {
      let points: readonly Point[] = [from, ...controls];
      while (points.length > 1)
        points = points.slice(1).map((point, at) => mix(points[at]!, point, step / CURVE_STEPS));
      ring.push(points[0]!);
    }
  };
  for (const [, command, rest] of path.matchAll(/([MLQCZ])([^MLQCZ]*)/g)) {
    const numbers = (rest!.match(/-?\d*\.?\d+(?:e[+-]?\d+)?/gi) ?? []).map(Number);
    const points = Array.from({ length: numbers.length >> 1 }, (_, at): Point => [
      numbers[2 * at]!,
      numbers[2 * at + 1]!,
    ]);
    if (command === 'M') rings.push((ring = points.slice(0, 1)));
    else if (command === 'L') points.forEach(lineTo);
    else if (command === 'Z') {
      if (ring[0]) lineTo(ring[0]);
    } else curveTo(points);
  }
  return rings.filter(({ length }) => length > 2);
}

const unit = ([x, y]: Point): Point => {
  const length = Math.hypot(x, y) || 1;
  return [x / length, y / length];
};
/** Down from a line that runs in `direction`. */
const dropped = ([x, y]: Point, [dx, dy]: Point, distance: number): Point => [
  x - dy * distance,
  y + dx * distance,
];

/** A line of the shape by the way along it, in points. */
class Track {
  readonly length: number;
  private readonly ends: readonly number[];
  /** The direction at each point. Between two points it turns evenly, as on the curve. */
  private readonly directions: readonly Point[];

  constructor(private readonly points: readonly Point[]) {
    let sum = 0;
    this.ends = points.map((point, at) => {
      const before = points[at - 1] ?? point;
      return (sum += Math.hypot(point[0] - before[0], point[1] - before[1]));
    });
    this.length = sum;
    this.directions = points.map((point, at) => {
      const [from, to] = [points[at - 1] ?? point, points[at + 1] ?? point];
      return unit([to[0] - from[0], to[1] - from[1]]);
    });
  }

  /** Beyond its ends the line goes straight on. */
  at(way: number): { readonly point: Point; readonly direction: Point } {
    const { points, ends, directions } = this;
    let to = ends.findIndex((end, at) => at > 0 && end >= way);
    if (to < 0) to = points.length - 1;
    const share = (way - ends[to - 1]!) / (ends[to]! - ends[to - 1]! || 1);
    const along = Math.min(1, Math.max(0, share));
    return {
      point: mix(points[to - 1]!, points[to]!, share),
      direction: unit(mix(directions[to - 1]!, directions[to]!, along)),
    };
  }

  /** The same line further down, away from the text on it. */
  below(distance: number): Track {
    if (distance === 0) return this;
    return new Track(
      this.points.map((point, at) => dropped(point, this.directions[at]!, distance))
    );
  }
}

/** The lines share the bands between the first and the second track, and so on. */
function between(
  lines: readonly ArtLine[],
  tracks: readonly Track[]
): readonly (readonly [InkedLine, Placer])[] {
  const bands = tracks.length / 2;
  const groups = Array.from({ length: bands }, (): InkedLine[] => []);
  lines.forEach((line, at) => {
    const band = Math.floor((at * bands) / Math.max(bands, lines.length));
    if (isInked(line)) groups[band]!.push(line);
  });
  return groups.flatMap((group, band) => {
    const top = Math.min(...group.map(({ ink, baseline }) => baseline + ink.top));
    const height = Math.max(...group.map(({ ink, baseline }) => baseline + ink.bottom)) - top;
    const left = Math.min(...group.map(({ ink }) => ink.left));
    const width = Math.max(...group.map(({ ink }) => ink.right)) - left;
    const [upper, lower] = [tracks[2 * band]!, tracks[2 * band + 1]!];
    return group.map((line) => [
      line,
      ([x, y]) => {
        const share = (x - left) / width;
        return mix(
          upper.at(share * upper.length).point,
          lower.at(share * lower.length).point,
          (line.baseline + y - top) / height
        );
      },
    ]);
  });
}

/**
 * Each line stands on a track of its own, and further ones below the last. It takes the whole track,
 * or in a `room` the place that it has there. A line that is longer than its track gets narrower.
 */
function along(
  lines: readonly ArtLine[],
  tracks: readonly Track[],
  scale: number,
  room: number | null
): readonly (readonly [InkedLine, Placer])[] {
  return lines.flatMap((line, at) => {
    if (!isInked(line)) return [];
    const own = Math.min(at, tracks.length - 1);
    const track = tracks[own]!.below((line.baseline - lines[own]!.baseline) * scale);
    const { left, right } = line.ink;
    const width = right - left;
    const taken = room === null ? track.length : Math.min(track.length, width * scale);
    const gaps = room === null ? 0 : Math.max(0, left) + Math.max(0, room - right);
    const start = gaps > 0 ? ((track.length - taken) * Math.max(0, left)) / gaps : 0;
    const placer: Placer = ([x, y]) => {
      const { point, direction } = track.at(start + ((x - left) * taken) / width);
      return dropped(point, direction, y * scale);
    };
    return [[line, placer] as const];
  });
}

/** Bends the glyphs of `lines` into the lines of a shape, given in points. */
export function bendLines(
  lines: readonly ArtLine[],
  guides: readonly TextArtGuide[],
  { scale = 1, room = null }: Readonly<{ scale?: number; room?: number | null }> = {}
): readonly (readonly Rings[])[] {
  const tracks = guides.map((guide) => new Track(guide));
  const placed =
    tracks.length % 2 === 0 ? between(lines, tracks) : along(lines, tracks, scale, room);
  return placed.map(([{ parts }, place]) =>
    parts.map((rings) => rings.map((ring) => ring.map(place)))
  );
}

/** The guides of a box in points. */
export const guidesInBox = (
  guides: readonly TextArtGuide[],
  { x, y, width, height }: Readonly<{ x: number; y: number; width: number; height: number }>
): readonly TextArtGuide[] =>
  guides.map((guide) => guide.map(([px, py]) => [x + px * width, y + py * height]));

/** A line in the room of the widest one: in the middle, at a side, or as wide. */
function inRoom(
  { ink, rings }: Readonly<{ ink: TextArtOutline['ink']; rings: Rings }>,
  room: number,
  align: LegacyTextArtProjection['align']
): Pick<ArtLine, 'ink' | 'parts'> {
  const width = ink.right - ink.left;
  const factor = align === 'stretch' ? room / width : 1;
  const free = room - width * factor;
  const start = align === 'left' ? 0 : align === 'right' ? free : free / 2;
  return {
    ink: { ...ink, left: start, right: start + width * factor },
    parts: [rings.map((ring) => ring.map(([x, y]) => [start + (x - ink.left) * factor, y]))],
  };
}

/**
 * The shapes of text art in a box of `width` by `height` points, or null when the face has no
 * outlines. `outlineOf` gives the glyphs of a line, `fontSizePt` high and `pitch` from line to line.
 * `inset` is the room that the text leaves at the sides, and above and below.
 */
export function shapeTextArt(
  textArt: LegacyTextArtProjection & { readonly guides: readonly TextArtGuide[] },
  width: number,
  height: number,
  outlineOf: (line: string) => TextArtOutline | null,
  {
    fontSizePt,
    pitch,
    inset,
  }: Readonly<{ fontSizePt: number; pitch: number; inset: readonly [x: number, y: number] }>
): TextArtLayout | null {
  const { align, flip, gradient, shadow, strokeWidthPt } = textArt;
  const texts = textArt.text.split('\n');
  const outlines = texts.map((text) => (text.trim() ? outlineOf(text) : null));
  if (texts.some((text, at) => text.trim() && !outlines[at])) return null;
  const widest = Math.max(...outlines.map((one) => (one ? one.ink.right - one.ink.left : 0)));
  const lines = outlines.map((one, at): ArtLine => ({
    ...(one
      ? inRoom({ ink: one.ink, rings: ringsOf(one.path, widest * LONGEST_STEP) }, widest, align)
      : { ink: null, parts: [] }),
    baseline: at * pitch,
  }));
  const guides = guidesInBox(textArt.guides, {
    x: inset[0],
    y: inset[1],
    width: width - 2 * inset[0],
    height: height - 2 * inset[1],
  });
  const bent = bendLines(lines, guides, { scale: (textArt.fontSizePt ?? fontSizePt) / fontSizePt });
  const reach = textArt.strokeHex === null ? 0 : strokeWidthPt / 2;
  let [left, top, right, bottom] = [0, 0, width, height];
  const subpathsEmu = bent.flatMap((parts) =>
    parts.flat().map((ring) =>
      ring.map(([px, py]) => {
        const [x, y] = [flip?.x ? width - px : px, flip?.y ? height - py : py];
        left = Math.min(left, x - reach);
        top = Math.min(top, y - reach);
        right = Math.max(right, x + reach);
        bottom = Math.max(bottom, y + reach);
        return { x: Math.round(x * EMU_PER_POINT), y: Math.round(y * EMU_PER_POINT) };
      })
    )
  );
  if (subpathsEmu.length === 0) return null;
  const [dx, dy] = shadow ? [shadow.dxEmu / EMU_PER_POINT, shadow.dyEmu / EMU_PER_POINT] : [0, 0];
  const shade =
    gradient &&
    placeGradient(gradient, width * EMU_PER_POINT, height * EMU_PER_POINT, [1, 0, 0, 1, 0, 0]);
  return {
    components: [
      freezeVectorShapeComponent({
        subpathsEmu,
        subpathsClosed: subpathsEmu.map(() => true),
        // Glyphs of a line can overlap, and overlapping ink is still ink.
        fillRule: 'nonzero',
        fillHex: gradient && shade ? gradientMeanColor(gradient).hex : textArt.fillHex,
        fillAlpha: textArt.fillAlpha,
        ...(shade ? { fillGradient: shade } : {}),
        strokeHex: textArt.strokeHex,
        strokeAlpha: textArt.strokeAlpha,
        strokeWidthEmu: Math.round(strokeWidthPt * EMU_PER_POINT),
        strokeJoin: 'round',
        ...(shadow ? { shadow } : {}),
      }),
    ],
    inkBounds: {
      left: Math.min(left, left + dx),
      top: Math.min(top, top + dy),
      right: Math.max(right, right + dx),
      bottom: Math.max(bottom, bottom + dy),
    },
  };
}
