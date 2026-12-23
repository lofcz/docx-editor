// The gradient of a VML fill (`v:fill/@type`, ECMA-376 Part 4, 19.1.2.5) as a DrawingML one.
//
// The colours run from `color2` to `color`, from the top down for the angle 0, and a positive angle
// turns them clockwise. `focus` moves `color2` along the way: at 50% it stands in the middle, with
// `color` on both sides, and at 100% at the end. A negative one changes the two colours.

import type { GradientFillSpec, GradientStop } from './drawing-gradient.ts';
import { attribute as a, color, numeric, vmlFraction } from './legacy-vml-values.ts';
import type { OoxmlElement } from './ooxml-tree.ts';

const MAX_STOPS = 32;
const share = (value: number | undefined, fallback: number): number =>
  value !== undefined && Number.isFinite(value) ? Math.min(1, Math.max(0, value)) : fallback;
const hexOf = (value: string | undefined, fallback: string): string =>
  (color(value, fallback) ?? fallback).slice(1).toUpperCase();

/** Between `color` (0) and `color2` (1), the colours of `colors` stand at their own places. */
function ramp(fill: OoxmlElement, base: string): readonly GradientStop[] {
  const [from, to] = [
    share(vmlFraction(a(fill, 'opacity')), 1),
    share(vmlFraction(a(fill, 'opacity2')), 1),
  ];
  const stop = (offset: number, hex: string): GradientStop => ({
    offset,
    hex,
    alpha: from + (to - from) * offset,
  });
  const listed = (a(fill, 'colors') ?? '')
    .split(';')
    .slice(0, MAX_STOPS)
    .flatMap((entry) => {
      const [place = '', name] = entry.trim().split(/\s+/);
      const hex = name === undefined ? null : color(name, '#ffffff');
      const offset = vmlFraction(place);
      return hex && offset !== undefined && offset >= 0 && offset <= 1
        ? [stop(offset, hexOf(hex, '#ffffff'))]
        : [];
    });
  if (listed.length > 1) return listed.sort((left, right) => left.offset - right.offset);
  return [stop(0, base), stop(1, hexOf(a(fill, 'color2'), '#ffffff'))];
}

/** Null for a fill that is no gradient. `base` is the first colour, `RRGGBB`. */
export function legacyGradient(
  fill: OoxmlElement | undefined,
  base: string
): GradientFillSpec | null {
  const type = (fill && a(fill, 'type'))?.trim().toLowerCase() ?? '';
  if (!fill || !type.startsWith('gradient')) return null;
  const own = ramp(fill, base);
  const reversed = (stops: readonly GradientStop[]): GradientStop[] =>
    stops.map((one) => ({ ...one, offset: 1 - one.offset })).reverse();
  if (type !== 'gradient')
    return {
      stops: reversed(own),
      shade: { kind: 'path', focus: [0.5, 0.5, 0.5, 0.5] },
      turnsWithShape: true,
    };
  const focus = numeric((a(fill, 'focus') ?? '0').trim().replace('%', '')) / 100;
  const place = share(Math.abs(focus), 0);
  const way = focus < 0 ? reversed(own) : own;
  const stops = [
    ...(place > 0 ? way.map((one) => ({ ...one, offset: one.offset * place })) : []),
    ...(place < 1
      ? reversed(way).map((one) => ({ ...one, offset: place + one.offset * (1 - place) }))
      : []),
  ];
  const angle = numeric(a(fill, 'angle') ?? '0');
  const degrees = 90 + (Number.isFinite(angle) ? angle : 0);
  return {
    stops,
    shade: { kind: 'linear', angleDegrees: ((degrees % 360) + 360) % 360, scaled: false },
    turnsWithShape: true,
  };
}
