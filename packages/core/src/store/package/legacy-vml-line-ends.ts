// The arrowheads of a VML line (`v:stroke` `startarrow` and `endarrow`, ECMA-376 Part 4,
// 19.1.2.21). They are the line ends of DrawingML under other names, and draw as those do.

import { projectLineEnds, type LineEnd, type LineEnds } from './drawing-line-arrowheads.ts';
import type { VectorShapeComponent } from './drawing-shape-projection.ts';
import { attribute as a } from './legacy-vml-values.ts';
import type { OoxmlElement } from './ooxml-tree.ts';

const TYPES: ReadonlyMap<string, LineEnd['type']> = new Map([
  ['block', 'triangle'],
  ['classic', 'stealth'],
  ['diamond', 'diamond'],
  ['oval', 'oval'],
  ['open', 'arrow'],
]);
const WIDTHS: ReadonlyMap<string, LineEnd['width']> = new Map([
  ['narrow', 'sm'],
  ['wide', 'lg'],
]);
const LENGTHS: ReadonlyMap<string, LineEnd['length']> = new Map([
  ['short', 'sm'],
  ['long', 'lg'],
]);

/** The line ends that a `v:stroke` asks for. A size that it does not name is the medium one. */
export function legacyLineEnds(stroke: OoxmlElement | undefined): LineEnds {
  const end = (prefix: 'startarrow' | 'endarrow'): LineEnd | undefined => {
    const type = stroke && TYPES.get((a(stroke, prefix) ?? '').trim().toLowerCase());
    return (
      type && {
        type,
        width: WIDTHS.get(a(stroke, `${prefix}width`) ?? '') ?? 'med',
        length: LENGTHS.get(a(stroke, `${prefix}length`) ?? '') ?? 'med',
      }
    );
  };
  const [head, tail] = [end('startarrow'), end('endarrow')];
  return { ...(head ? { head } : {}), ...(tail ? { tail } : {}) };
}

/** The component with its open paths ending in the arrowheads of its line. */
export function withLegacyLineEnds(
  component: VectorShapeComponent,
  ends: LineEnds
): VectorShapeComponent {
  if (component.strokeHex === null || (!ends.head && !ends.tail)) return component;
  const { subpathsEmu, subpathsClosed, fillHex, strokeWidthEmu } = component;
  const closed = subpathsEmu.map((_, at) => subpathsClosed?.[at] ?? true);
  const drawn = projectLineEnds(subpathsEmu, closed, ends, strokeWidthEmu, fillHex === null);
  if (!drawn || drawn.arrows.length === 0) return component;
  return { ...component, subpathsEmu: drawn.paths, arrowheadsEmu: drawn.arrows };
}
