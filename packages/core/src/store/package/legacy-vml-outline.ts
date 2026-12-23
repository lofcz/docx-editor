// The outline of any VML shape. There is always one: the path of the shape or of its template, else
// the standard shape that its type number names, else its box.
//
// A document writes a `v:shapetype` once, and later shapes name it by id. The standard ids carry the
// shape number (`_x0000_t98`, a scroll), which stands for the same shape everywhere.

import {
  evaluateGeometry,
  presetGeometryDefinition,
  type EvaluatedGeometry,
} from './drawing-geometry-engine.ts';
import { vmlCoordinate, vmlFormulaValues, vmlOperands } from './legacy-vml-formulas.ts';
import { vmlPathGeometry } from './legacy-vml-path.ts';
import {
  attribute as a,
  children,
  coordOrigin,
  named,
  numeric,
  OFFICE,
  pair,
  VML,
  vmlFraction,
} from './legacy-vml-values.ts';
import type { OoxmlElement } from './ooxml-tree.ts';

/** The preset of each standard shape number, from 1 on. An empty place has no outline of its own. */
const PRESETS: readonly string[] = (
  'rect roundRect ellipse diamond triangle rtTriangle parallelogram trapezoid hexagon octagon plus ' +
  'star5 rightArrow rightArrow homePlate cube wedgeRoundRectCallout star16 arc line plaque can ' +
  'donut - - - - - - - - straightConnector1 bentConnector2 bentConnector3 bentConnector4 ' +
  'bentConnector5 curvedConnector2 curvedConnector3 curvedConnector4 curvedConnector5 callout1 ' +
  'callout2 callout3 accentCallout1 accentCallout2 accentCallout3 borderCallout1 borderCallout2 ' +
  'borderCallout3 accentBorderCallout1 accentBorderCallout2 accentBorderCallout3 ribbon ribbon2 ' +
  'chevron pentagon noSmoking star8 star16 star32 wedgeRectCallout wedgeRoundRectCallout ' +
  'wedgeEllipseCallout wave foldedCorner leftArrow downArrow upArrow leftRightArrow upDownArrow ' +
  'irregularSeal1 irregularSeal2 lightningBolt heart rect quadArrow leftArrowCallout ' +
  'rightArrowCallout upArrowCallout downArrowCallout leftRightArrowCallout upDownArrowCallout ' +
  'quadArrowCallout bevel leftBracket rightBracket leftBrace rightBrace leftUpArrow bentUpArrow ' +
  'bentArrow star24 stripedRightArrow notchedRightArrow blockArc smileyFace verticalScroll ' +
  'horizontalScroll circularArrow circularArrow uturnArrow curvedRightArrow curvedLeftArrow ' +
  'curvedUpArrow curvedDownArrow cloudCallout ellipseRibbon ellipseRibbon2 flowChartProcess ' +
  'flowChartDecision flowChartInputOutput flowChartPredefinedProcess flowChartInternalStorage ' +
  'flowChartDocument flowChartMultidocument flowChartTerminator flowChartPreparation ' +
  'flowChartManualInput flowChartManualOperation flowChartConnector flowChartPunchedCard ' +
  'flowChartPunchedTape flowChartSummingJunction flowChartOr flowChartCollate flowChartSort ' +
  'flowChartExtract flowChartMerge flowChartOfflineStorage flowChartOnlineStorage ' +
  'flowChartMagneticTape flowChartMagneticDisk flowChartMagneticDrum flowChartDisplay ' +
  'flowChartDelay ' +
  '- '.repeat(40) +
  'flowChartAlternateProcess flowChartOffpageConnector callout1 accentCallout1 borderCallout1 ' +
  'accentBorderCallout1 leftRightUpArrow sun moon bracketPair bracePair star4 doubleWave ' +
  'actionButtonBlank actionButtonHome actionButtonHelp actionButtonInformation ' +
  'actionButtonForwardNext actionButtonBackPrevious actionButtonEnd actionButtonBeginning ' +
  'actionButtonReturn actionButtonDocument actionButtonSound actionButtonMovie rect rect'
).split(' ');

const ELEMENT_PRESETS: ReadonlyMap<string, string> = new Map([
  ['rect', 'rect'],
  ['roundrect', 'roundRect'],
  ['oval', 'ellipse'],
  ['arc', 'arc'],
]);

/** The number of the standard shape that a shape is, or undefined for one of its own. */
export function legacyShapeNumber(node: OoxmlElement): number | undefined {
  const digits =
    /^#?_x0000_t(\d{1,3})$/.exec(a(node, 'type')?.trim() ?? '')?.[1] ?? a(node, 'spt', OFFICE);
  const value = digits === undefined ? NaN : Number(digits);
  return Number.isInteger(value) ? value : undefined;
}

/** The `v:shapetype` in `host` that `node` names with its `type`, if the host holds it. */
export function legacyTemplateOf(host: OoxmlElement, node: OoxmlElement): OoxmlElement | undefined {
  const type = a(node, 'type');
  const id = type?.startsWith('#') ? type.slice(1) : undefined;
  return id
    ? children(host).find((child) => named(child, VML, 'shapetype') && a(child, 'id') === id)
    : undefined;
}

/** Adjust values: the template's, with each one that the shape writes replacing it. */
function adjustments(template: OoxmlElement | undefined, node: OoxmlElement): number[] {
  return legacyAdjustments(template, node).map((value) => value ?? 0);
}

/** The same, undefined where neither writes one. */
export function legacyAdjustments(
  template: OoxmlElement | undefined,
  node: OoxmlElement
): (number | undefined)[] {
  const [base, own] = [template, node].map((from) => ((from && a(from, 'adj')) ?? '').split(','));
  return Array.from({ length: Math.min(16, Math.max(base!.length, own!.length)) }, (_, at) => {
    const raw = (own![at] ?? '').trim() || (base![at] ?? '').trim();
    // An angle counts 65536 to a degree, so it is larger than other numbers of a file.
    return /^-?\d{1,10}(\.\d{1,6})?$/.test(raw) ? Number(raw) : undefined;
  });
}

function fromPath(
  template: OoxmlElement | undefined,
  node: OoxmlElement,
  width: number,
  height: number
): EvaluatedGeometry | null {
  const own = (name: string) => a(node, name) ?? (template && a(template, name));
  const path = own('path');
  const size = pair(own('coordsize') ?? '21600,21600');
  const origin = coordOrigin(own('coordorigin') ?? '0,0');
  if (!path || !size || !origin || size.some((side) => side < 0)) return null;
  const from = [node, ...(template ? [template] : [])];
  const child = (name: string) =>
    from.flatMap((one) => children(one).filter((inner) => named(inner, VML, name)));
  const list = child('formulas').find((one) => children(one).length > 0);
  const formulas = vmlFormulaValues(list ? children(list).map((one) => a(one, 'eqn') ?? '') : [], {
    width: size[0],
    height: size[1],
    adjust: adjustments(template, node),
  });
  const paths = formulas && vmlPathGeometry(path, formulas, size, origin);
  if (!paths) return null;
  const geometry = evaluateGeometry({ avLst: [], gdLst: [], textRect: null, paths }, width, height);
  if (!geometry) return null;
  // A path that never leaves its first point is no outline.
  const drawn = geometry.paths.flatMap(({ subpaths }) => subpaths.flatMap(({ points }) => points));
  if (drawn.every(({ x, y }) => x === drawn[0]!.x && y === drawn[0]!.y)) return null;
  const rect = child('path')
    .map((one) => a(one, 'textboxrect'))
    .find((one) => one !== undefined);
  const values = vmlOperands(rect?.split(';')[0] ?? '').map((one) => vmlCoordinate(one, formulas));
  if (values.length !== 4 || !values.every(Number.isFinite)) return geometry;
  const share = (value: number, axis: 0 | 1) =>
    size[axis] > 0 ? Math.min(1, Math.max(0, (value - origin[axis]) / size[axis])) : 0;
  const [left, top] = [share(values[0]!, 0), share(values[1]!, 1)];
  const [right, bottom] = [share(values[2]!, 0), share(values[3]!, 1)];
  if (!(left < right && top < bottom)) return geometry;
  return {
    ...geometry,
    textRect: {
      left: left * width,
      top: top * height,
      right: right * width,
      bottom: bottom * height,
    },
  };
}

/** The adjust values of a preset that the shape's own attributes name. */
function presetAdjust(node: OoxmlElement, preset: string): ReadonlyMap<string, number> | undefined {
  if (preset === 'roundRect') {
    const arc = vmlFraction(a(node, 'arcsize')) ?? 0.2;
    const share = Number.isFinite(arc) ? Math.min(0.5, Math.max(0, arc)) : 0.2;
    return new Map([['adj', Math.round(share * 100_000)]]);
  }
  if (node.localName !== 'arc') return undefined;
  // VML counts from the top of the ellipse, DrawingML from its right side.
  const angle = (name: string, fallback: number) => {
    const value = numeric(a(node, name) ?? String(fallback));
    const degrees = Number.isFinite(value) ? value : fallback;
    return ((((degrees - 90) % 360) + 360) % 360) * 60_000;
  };
  return new Map([
    ['adj1', angle('startangle', 0)],
    ['adj2', angle('endangle', 90)],
  ]);
}

/**
 * The outline of a shape of `width` by `height` EMU, and the area that its text lays out in.
 * `host` is the `w:pict` that can hold its template.
 */
export function legacyOutline(
  host: OoxmlElement,
  node: OoxmlElement,
  width: number,
  height: number
): EvaluatedGeometry {
  const template = legacyTemplateOf(host, node);
  if (node.localName === 'shape' || node.localName === 'image') {
    const drawn = fromPath(template, node, width, height);
    if (drawn) return drawn;
  }
  const number = legacyShapeNumber(node) ?? (template && legacyShapeNumber(template));
  const names = [ELEMENT_PRESETS.get(node.localName), PRESETS[(number ?? 0) - 1], 'rect'];
  for (const name of names) {
    const definition = name ? presetGeometryDefinition(name) : null;
    const geometry =
      definition && evaluateGeometry(definition, width, height, presetAdjust(node, name!));
    if (geometry && geometry.paths.length > 0) return geometry;
  }
  throw new Error('The rectangle has an outline.');
}
