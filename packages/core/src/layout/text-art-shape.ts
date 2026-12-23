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
const LONGEST_STEP = 1 / 40;

type Point = readonly [x: number, y: number];
type Placer = (point: Point) => Point;
/** Ways of the pen that end where they start, in points of the unfitted text. */
type Rings = readonly (readonly Point[])[];

interface Line {
  readonly rings: Rings;
  readonly ink: TextArtOutline['ink'];
  readonly baseline: number;
}

const mix = ([ax, ay]: Point, [bx, by]: Point, share: number): Point => [
  ax + (bx - ax) * share,
  ay + (by - ay) * share,
];

/** The rings of path data with `M`, `L`, `Q`, `C` and `Z`. A long straight part gets points between. */
function ringsOf(path: string, longest: number): Rings {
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

/** A line of the shape by the way along it, in points. */
class Track {
  readonly length: number;
  private readonly ends: readonly number[];

  constructor(private readonly points: readonly Point[]) {
    let sum = 0;
    this.ends = points.map((point, at) => {
      const before = points[at - 1] ?? point;
      return (sum += Math.hypot(point[0] - before[0], point[1] - before[1]));
    });
    this.length = sum;
  }

  /** Beyond its ends the line goes straight on. */
  at(way: number): { readonly point: Point; readonly direction: Point } {
    const { points, ends } = this;
    let to = ends.findIndex((end, at) => at > 0 && end >= way);
    if (to < 0) to = points.length - 1;
    const [from, end] = [points[to - 1]!, points[to]!];
    const length = ends[to]! - ends[to - 1]! || 1;
    const direction: Point = [(end[0] - from[0]) / length, (end[1] - from[1]) / length];
    const rest = way - ends[to - 1]!;
    return { point: [from[0] + direction[0] * rest, from[1] + direction[1] * rest], direction };
  }
}

/** How a line of its own width stands in the room of the widest one. */
function across(line: Line, room: number, align: LegacyTextArtProjection['align']) {
  const width = line.ink.right - line.ink.left;
  if (align === 'stretch') return (x: number) => ((x - line.ink.left) * room) / width;
  const start = align === 'left' ? 0 : align === 'right' ? room - width : (room - width) / 2;
  return (x: number) => x - line.ink.left + start;
}

/** The lines of text share the bands between the first and the second track, and so on. */
function between(
  lines: readonly (Line | null)[],
  tracks: readonly Track[],
  align: LegacyTextArtProjection['align']
): readonly (readonly [Line, Placer])[] {
  const bands = tracks.length / 2;
  const groups = Array.from({ length: bands }, (): Line[] => []);
  lines.forEach((line, at) => {
    const band = Math.floor((at * bands) / Math.max(bands, lines.length));
    if (line) groups[band]!.push(line);
  });
  return groups.flatMap((group, band) => {
    const top = Math.min(...group.map(({ ink, baseline }) => baseline + ink.top));
    const height = Math.max(...group.map(({ ink, baseline }) => baseline + ink.bottom)) - top;
    const width = Math.max(...group.map(({ ink }) => ink.right - ink.left));
    const [upper, lower] = [tracks[2 * band]!, tracks[2 * band + 1]!];
    return group.map((line) => {
      const place = across(line, width, align);
      return [
        line,
        ([x, y]) => {
          const share = place(x) / width;
          return mix(
            upper.at(share * upper.length).point,
            lower.at(share * lower.length).point,
            (line.baseline + y - top) / height
          );
        },
      ] as const;
    });
  });
}

/** Each line of text stands on a track of its own, and further ones below the last. */
function along(
  lines: readonly (Line | null)[],
  tracks: readonly Track[],
  align: LegacyTextArtProjection['align'],
  scale: number
): readonly (readonly [Line, Placer])[] {
  return lines.flatMap((line, at) => {
    if (!line) return [];
    const track = tracks[Math.min(at, tracks.length - 1)]!;
    const last = lines[tracks.length - 1];
    const below = at < tracks.length ? 0 : line.baseline - (last?.baseline ?? 0);
    const width = (line.ink.right - line.ink.left) * scale;
    // Text that is longer than its track gets narrower.
    const room = align === 'stretch' ? track.length : Math.max(track.length, width);
    const place = across(line, room / scale, align);
    const squeeze = track.length / room;
    const placer: Placer = ([x, y]) => {
      const { point, direction } = track.at(place(x) * scale * squeeze);
      const drop = (y + below) * scale;
      return [point[0] - direction[1] * drop, point[1] + direction[0] * drop];
    };
    return [[line, placer] as const];
  });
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
  const lines = outlines.map(
    (one, at): Line | null =>
      one && { ink: one.ink, rings: ringsOf(one.path, widest * LONGEST_STEP), baseline: at * pitch }
  );
  const tracks = textArt.guides.map(
    (guide) =>
      new Track(
        guide.map(([x, y]) => [
          inset[0] + x * (width - 2 * inset[0]),
          inset[1] + y * (height - 2 * inset[1]),
        ])
      )
  );
  const placed =
    tracks.length % 2 === 0
      ? between(lines, tracks, align)
      : along(lines, tracks, align, (textArt.fontSizePt ?? fontSizePt) / fontSizePt);
  const reach = textArt.strokeHex === null ? 0 : strokeWidthPt / 2;
  let [left, top, right, bottom] = [0, 0, width, height];
  const subpathsEmu = placed.flatMap(([line, place]) =>
    line.rings.map((ring) =>
      ring.map((point) => {
        const [px, py] = place(point);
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
