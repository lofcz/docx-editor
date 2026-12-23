// Any VML drawing as vector members: shapes, lines, pictures and text boxes, in groups at any depth.
//
// This is the reading for what the exact readers refuse. It never leaves a shape out: an outline it
// cannot trace is the shape's box, and a property it does not know keeps its default. Each member
// stands where the coordinate systems of its groups put it (`coordorigin`, `coordsize`; ECMA-376
// Part 4, 19.1.2.7), with their turns and flips.

import { shapePointTransform, pathFillColor } from './drawing-shape-geometry.ts';
import type { GroupPictureProjection } from './drawing-group-picture.ts';
import type {
  TextboxStoryProjection,
  VectorShapeComponent,
  VectorShapeProjection,
} from './drawing-shape-projection.ts';
import { transformPath, type VectorShapePoint } from './drawing-vector-point.ts';
import { freezeVectorShapeComponent } from './drawing-vector-freeze.ts';
import type { GroupTextboxProjection } from './group-textbox-projection.ts';
import { legacyImageEffects } from './legacy-vml-image-effects.ts';
import { legacyOutline, legacyShapeNumber, legacyTemplateOf } from './legacy-vml-outline.ts';
import { legacyLineShape, type LegacyLineEnds } from './legacy-vml-shapes.ts';
import { legacyTextbox, legacyTextboxStory } from './legacy-vml-textbox.ts';
import { legacyDashPattern, legacyTextboxShadow } from './legacy-vml-textbox-stroke.ts';
import {
  attribute as a,
  children,
  color,
  coordOrigin,
  legacyRotationDegrees,
  looseStyleOf,
  named,
  numeric,
  off,
  OFFICE,
  pair,
  points,
  VML,
  VML_SHAPE_ELEMENTS,
  vmlFraction,
} from './legacy-vml-values.ts';
import { RELATIONSHIPS_NAMESPACE_URI, type OoxmlElement } from './ooxml-tree.ts';

const EMU_PER_POINT = 12_700;
// Safety nets against a file that never ends. Drawings stay far below them.
const MAX_MEMBERS = 4096;
const MAX_DEPTH = 32;
const PICTURE_SHAPE = 75;
const LINE_SHAPES: ReadonlySet<number> = new Set([20, 32]);

export interface LegacyMembers {
  readonly vectorShape: VectorShapeProjection | null;
  readonly groupTextboxes: readonly GroupTextboxProjection[] | null;
  readonly groupPictures: readonly GroupPictureProjection[];
}

interface Box {
  readonly x: number;
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

/** How a member stands in the drawing: the turns and flips of the groups around it. */
interface Place {
  readonly point: (point: VectorShapePoint) => VectorShapePoint;
  /** Clockwise degrees. */
  readonly turn: number;
  readonly isMirrored: boolean;
}

interface Output {
  readonly host: OoxmlElement;
  readonly components: VectorShapeComponent[];
  readonly texts: GroupTextboxProjection[];
  readonly pictures: GroupPictureProjection[];
  members: number;
}

const isShapeElement = (node: OoxmlElement): boolean =>
  node.namespaceUri === VML && VML_SHAPE_ELEMENTS.has(node.localName);
const emu = (value: number): number => Math.round(value * EMU_PER_POINT);
const frameOf = ({ x, y, width, height }: Box) =>
  Object.freeze({ x: emu(x), y: emu(y), cx: emu(width), cy: emu(height) });

function flipOf(style: ReadonlyMap<string, string>): { readonly x: boolean; readonly y: boolean } {
  const axes = (style.get('flip') ?? '').toLowerCase().split(/\s+/);
  return { x: axes.includes('x'), y: axes.includes('y') };
}

/** The place of what lies in `box` when the box turns and flips about its own centre. */
function within(place: Place, box: Box, style: ReadonlyMap<string, string>): Place {
  const flip = flipOf(style);
  const rotation = legacyRotationDegrees(style.get('rotation'));
  const degrees = Number.isFinite(rotation) ? rotation : 0;
  if (!flip.x && !flip.y && degrees === 0) return place;
  const { cx, cy, x, y } = frameOf(box);
  const own = shapePointTransform({ cx, cy }, flip.x, flip.y, degrees);
  return {
    point: (point) => {
      const { x: dx, y: dy } = own({ x: point.x - x, y: point.y - y });
      return place.point({ x: x + dx, y: y + dy });
    },
    turn: place.turn + (place.isMirrored ? -degrees : degrees),
    isMirrored: place.isMirrored !== (flip.x !== flip.y),
  };
}

/** A box of the same size around the place of its centre. The turn is for the reader of the frame. */
function placedFrame(box: Box, place: Place) {
  const { x, y, cx, cy } = frameOf(box);
  const centre = place.point({ x: x + cx / 2, y: y + cy / 2 });
  return Object.freeze({
    x: Math.round(centre.x - cx / 2),
    y: Math.round(centre.y - cy / 2),
    cx,
    cy,
  });
}

const turnOf = ({ turn }: Place): number => ((turn % 360) + 360) % 360;

/** The fill and the outline of a shape. What cannot be read keeps the default of VML. */
function inkOf(host: OoxmlElement, node: OoxmlElement) {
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
  return {
    fillHex:
      isOn('filled', fill, 'fillok') && !(isFrame && own('fillcolor') === undefined)
        ? hex(colourOf(fill, 'fillcolor', '#ffffff'))
        : null,
    fillAlpha: Number.isFinite(opacity) ? Math.min(1, Math.max(0, opacity)) : 1,
    strokeHex:
      isOn('stroked', stroke, 'strokeok') && !(isFrame && own('strokecolor') === undefined)
        ? hex(colourOf(stroke, 'strokecolor', '#000000'))
        : null,
    strokeWidthEmu: emu(Number.isFinite(weight) && weight >= 0 ? Math.min(weight, 1000) : 0.75),
    dash: legacyDashPattern(stroke),
    shadow: legacyTextboxShadow(child('shadow')),
  };
}

type Ink = ReturnType<typeof inkOf>;

/** Whether the path of a shape only guides its text (`v:textpath`), so that it is never drawn. */
function guidesText(host: OoxmlElement, node: OoxmlElement): boolean {
  const template = legacyTemplateOf(host, node);
  const path = [node, ...(template ? [template] : [])]
    .flatMap((from) => children(from))
    .find((one) => named(one, VML, 'textpath') && a(one, 'on') !== undefined);
  const number = legacyShapeNumber(node) ?? 0;
  return path ? !off(a(path, 'on')) : number >= 136 && number <= 175;
}

/** The parts of an outline as components, each with the fill and the outline that it asks for. */
export function legacyOutlineComponents(
  host: OoxmlElement,
  node: OoxmlElement,
  size: Readonly<{ cx: number; cy: number }>,
  ink: Ink,
  place: (point: VectorShapePoint) => VectorShapePoint
): VectorShapeComponent[] {
  const { fillHex, fillAlpha, strokeHex, strokeWidthEmu, dash, shadow } = ink;
  return legacyOutline(host, node, size.cx, size.cy).paths.flatMap((path, index) => {
    const fill = fillHex === null ? null : pathFillColor({ hex: fillHex, alpha: 1 }, path.fill);
    const stroke = path.stroke ? strokeHex : null;
    if (!fill && stroke === null) return [];
    return freezeVectorShapeComponent({
      subpathsEmu: path.subpaths.map(({ points: own }) =>
        transformPath(own, (point) => {
          const { x, y } = place(point);
          return { x: Math.round(x), y: Math.round(y) };
        })
      ),
      subpathsClosed: path.subpaths.map(({ closed }) => closed),
      fillHex: fill?.hex ?? null,
      fillAlpha,
      strokeHex: stroke,
      strokeAlpha: 1,
      strokeWidthEmu: stroke === null ? 0 : strokeWidthEmu,
      ...(dash ? { strokeDash: dash } : {}),
      ...(shadow && index === 0
        ? {
            shadow: {
              dxEmu: shadow.offsetXEmu,
              dyEmu: shadow.offsetYEmu,
              blurEmu: 0,
              hex: shadow.hex,
              alpha: shadow.alpha,
            },
          }
        : {}),
    });
  });
}

/** The embedded picture of a shape: that of its `v:imagedata`, or of a picture fill. */
function pictureOf(
  host: OoxmlElement,
  node: OoxmlElement,
  box: Box,
  place: Place
): GroupPictureProjection | null {
  const image = children(node).find((one) => named(one, VML, 'imagedata'));
  const fill = children(node).find((one) => named(one, VML, 'fill') && a(one, 'type') === 'frame');
  const source = image ?? fill;
  const id =
    source &&
    (a(source, 'id', RELATIONSHIPS_NAMESPACE_URI) ??
      a(source, 'pict', RELATIONSHIPS_NAMESPACE_URI) ??
      a(source, 'relid', OFFICE));
  if (!source || !id) return null;
  // The part of an embedded object or a control is never read, so it is never a picture.
  const isObject = (one: OoxmlElement) => !isShapeElement(one) && !named(one, VML, 'shapetype');
  if (
    children(host).some((one) => isObject(one) && a(one, 'id', RELATIONSHIPS_NAMESPACE_URI) === id)
  )
    return null;
  const crop = (side: string): number => {
    const value = vmlFraction(a(source, `crop${side}`)) ?? 0;
    return Number.isFinite(value) ? Math.min(0.99, Math.max(-10, value)) : 0;
  };
  const cut = {
    left: crop('left'),
    top: crop('top'),
    right: crop('right'),
    bottom: crop('bottom'),
  };
  // A crop that leaves nothing of the picture is no crop.
  const across = cut.left + cut.right < 1;
  const down = cut.top + cut.bottom < 1;
  const effects = image ? legacyImageEffects(image) : null;
  const turn = turnOf(place);
  return Object.freeze({
    embeddedRelationshipId: id,
    linkedRelationshipId: null,
    crop: Object.freeze({
      left: across ? cut.left : 0,
      top: down ? cut.top : 0,
      right: across ? cut.right : 0,
      bottom: down ? cut.bottom : 0,
    }),
    frameEmu: placedFrame(box, place),
    ...(turn ? { rotationDegrees: turn } : {}),
    ...(place.isMirrored ? { flipH: true as const } : {}),
    ...(effects ? { effects } : {}),
    memberNodeId: source.id,
    alternateContent: false,
  });
}

/** The two ends of a line in the units of its group, which `toPoints` turns into points. */
function endsOf(
  node: OoxmlElement,
  read: (value: string) => readonly [number, number] | null
): readonly [readonly [number, number], readonly [number, number]] | null {
  const [from, to] = [read(a(node, 'from') ?? '0,0'), read(a(node, 'to') ?? '0,0')];
  return from && to ? [from, to] : null;
}

function addLine(
  node: OoxmlElement,
  box: Box,
  ends: LegacyLineEnds,
  place: Place,
  out: Output
): void {
  const at = (point: VectorShapePoint) =>
    place.point({ x: point.x + emu(box.x), y: point.y + emu(box.y) });
  const shape = legacyLineShape(node, box.width, box.height, ends);
  const { strokeHex, strokeWidthEmu, dash } = inkOf(out.host, node);
  const plain: VectorShapeComponent = {
    subpathsEmu: [ends.map(([x, y]) => ({ x: emu(x), y: emu(y) }))],
    subpathsClosed: [false],
    fillHex: null,
    fillAlpha: 1,
    strokeHex,
    strokeAlpha: 1,
    strokeWidthEmu,
    ...(dash ? { strokeDash: dash } : {}),
  };
  for (const component of shape?.components ?? [plain])
    out.components.push(
      freezeVectorShapeComponent({
        ...component,
        subpathsEmu: component.subpathsEmu.map((path) => transformPath(path, at)),
        ...(component.arrowheadsEmu
          ? { arrowheadsEmu: component.arrowheadsEmu.map((path) => transformPath(path, at)) }
          : {}),
      })
    );
}

/** The points of `v:polyline` or the ends and controls of `v:curve`, as a path of the drawing. */
function addPath(node: OoxmlElement, scale: Scale, place: Place, out: Output): void {
  const read = (name: string): VectorShapePoint | null => {
    const value = scale.read(a(node, name) ?? '0,0');
    return value && { x: emu(value[0]), y: emu(value[1]) };
  };
  let path: VectorShapePoint[];
  let isClosed = false;
  if (node.localName === 'curve') {
    const [from, first, second, to] = ['from', 'control1', 'control2', 'to'].map(read);
    if (!from || !first || !second || !to) return;
    path = Array.from({ length: 17 }, (_, index) => {
      const [t, u] = [index / 16, 1 - index / 16];
      const mix = (axis: 'x' | 'y') =>
        u ** 3 * from[axis] +
        3 * u * u * t * first[axis] +
        3 * u * t * t * second[axis] +
        t ** 3 * to[axis];
      return { x: mix('x'), y: mix('y') };
    });
    const controls = { steps: 16, x1: first.x, y1: first.y, x2: second.x, y2: second.y };
    path[0] = { ...path[0]!, cubicTo: controls };
  } else {
    const values = (a(node, 'points') ?? '').trim().split(/[\s,]+/);
    path = Array.from({ length: Math.min(2048, values.length >> 1) }, (_, index) => {
      const [x, y] = scale.read(`${values[2 * index]},${values[2 * index + 1]}`) ?? [NaN, NaN];
      return { x: emu(x), y: emu(y) };
    }).filter(({ x, y }) => Number.isFinite(x) && Number.isFinite(y));
    const [first, last] = [path[0], path.at(-1)];
    isClosed = path.length > 3 && first?.x === last?.x && first?.y === last?.y;
  }
  if (path.length < 2) return;
  const { fillHex, fillAlpha, strokeHex, strokeWidthEmu, dash } = inkOf(out.host, node);
  out.components.push(
    freezeVectorShapeComponent({
      subpathsEmu: [transformPath(path, place.point)],
      subpathsClosed: [isClosed],
      fillHex,
      fillAlpha,
      strokeHex,
      strokeAlpha: 1,
      strokeWidthEmu,
      ...(dash ? { strokeDash: dash } : {}),
    })
  );
}

/** From the units of a group to points of the drawing, before turns and flips. */
interface Scale {
  /** A point such as `10,20`. */
  read(value: string): readonly [number, number] | null;
  box(node: OoxmlElement, style: ReadonlyMap<string, string>): Box;
}

/** The units of the drawing itself: lengths such as `12pt`, from the corner of the first shape. */
export function drawingScale(origin: Readonly<{ x: number; y: number }>): Scale {
  const length = (value: string | undefined): number => {
    const read = points(value ?? '0');
    return Number.isFinite(read) ? read : 0;
  };
  return {
    read(value) {
      const [x, y] = value.split(',').map((part) => length(part.trim() || '0'));
      return [(x ?? 0) - origin.x, (y ?? 0) - origin.y];
    },
    box: (_node, style) => ({
      x: length(style.get('margin-left') ?? style.get('left')) - origin.x,
      y: length(style.get('margin-top') ?? style.get('top')) - origin.y,
      width: Math.max(0, length(style.get('width'))),
      height: Math.max(0, length(style.get('height'))),
    }),
  };
}

function groupScale(group: OoxmlElement, frame: Box): Scale {
  const origin = coordOrigin(a(group, 'coordorigin') ?? '0,0') ?? [0, 0];
  const size = pair(a(group, 'coordsize') ?? '1000,1000') ?? [1000, 1000];
  const [sx, sy] = [size[0] ? frame.width / size[0] : 0, size[1] ? frame.height / size[1] : 0];
  const length = (value: string | undefined): number => {
    const read = numeric(value ?? '0');
    return Number.isFinite(read) ? read : 0;
  };
  return {
    read(value) {
      const read = coordOrigin(value);
      return read && [frame.x + (read[0] - origin[0]) * sx, frame.y + (read[1] - origin[1]) * sy];
    },
    box: (_node, style) => ({
      x: frame.x + (length(style.get('left')) - origin[0]) * sx,
      y: frame.y + (length(style.get('top')) - origin[1]) * sy,
      width: Math.abs(length(style.get('width')) * sx),
      height: Math.abs(length(style.get('height')) * sy),
    }),
  };
}

function addShape(
  node: OoxmlElement,
  style: ReadonlyMap<string, string>,
  box: Box,
  outer: Place,
  out: Output
): void {
  const place = within(outer, box, style);
  if (LINE_SHAPES.has(legacyShapeNumber(node) ?? 0)) {
    const { width, height } = box;
    addLine(
      node,
      box,
      Object.freeze([
        [0, 0],
        [width, height],
      ]) as LegacyLineEnds,
      place,
      out
    );
    return;
  }
  if (guidesText(out.host, node)) return;
  const { x, y, cx, cy } = frameOf(box);
  const picture = pictureOf(out.host, node, box, place);
  if (picture) out.pictures.push(picture);
  const ink = inkOf(out.host, node);
  out.components.push(
    ...legacyOutlineComponents(
      out.host,
      node,
      { cx, cy },
      // The picture covers the fill of its frame.
      picture ? { ...ink, fillHex: null } : ink,
      (point) => place.point({ x: point.x + x, y: point.y + y })
    )
  );
  const textbox = legacyTextbox(node);
  if (!textbox) return;
  const upright = new Map(style);
  // The member turns as a whole, so its story keeps to its own box.
  upright.delete('rotation');
  const story = legacyTextboxStory(node, textbox, upright, out.host, box.width, box.height);
  const rotationDegrees = turnOf({ ...place, turn: place.turn });
  out.texts.push(
    Object.freeze({
      memberNodeId: node.id,
      frameEmu: placedFrame(box, place),
      story,
      rotationDegrees,
    })
  );
}

function addMembers(
  nodes: readonly OoxmlElement[],
  scale: Scale,
  place: Place,
  depth: number,
  out: Output
): void {
  for (const node of nodes) {
    if (!isShapeElement(node)) continue;
    if ((out.members += 1) > MAX_MEMBERS) return;
    const style = looseStyleOf(node);
    if (style.get('visibility') === 'hidden') continue;
    const before = [out.pictures.length, out.components.length] as const;
    if (node.localName === 'line') {
      const ends = endsOf(node, scale.read);
      if (!ends) continue;
      const [[x1, y1], [x2, y2]] = ends;
      const [x, y] = [Math.min(x1, x2), Math.min(y1, y2)];
      const box = { x, y, width: Math.abs(x2 - x1), height: Math.abs(y2 - y1) };
      const local = [
        [x1 - x, y1 - y],
        [x2 - x, y2 - y],
      ] as unknown as LegacyLineEnds;
      addLine(node, box, local, within(place, box, style), out);
    } else if (node.localName === 'polyline' || node.localName === 'curve')
      addPath(node, scale, place, out);
    else {
      const box = scale.box(node, style);
      if (node.localName !== 'group') addShape(node, style, box, place, out);
      else if (depth < MAX_DEPTH)
        addMembers(
          children(node),
          groupScale(node, box),
          within(place, box, style),
          depth + 1,
          out
        );
    }
    // Members paint in the order of the document, over the pictures before them.
    if (node.localName === 'group' || before[0] === 0) continue;
    for (let at = before[1]; at < out.components.length; at += 1)
      out.components[at] = { ...out.components[at]!, picturesBelow: before[0] };
  }
}

const holdsText = (node: OoxmlElement): boolean =>
  legacyTextbox(node) !== undefined ||
  (node.localName === 'group' && children(node).some((child) => holdsText(child)));

/**
 * The box of a drawing from its first shape, in points, and the corner that its members count
 * from. Null for a shape without a size.
 */
export function legacyDrawingBox(root: OoxmlElement, style: ReadonlyMap<string, string>) {
  const plain = drawingScale({ x: 0, y: 0 });
  const { x, y, width, height } = plain.box(root, style);
  if (width > 0 && height > 0) return { origin: { x, y }, left: x, top: y, width, height };
  // A line has its ends, a polyline or a curve its points, and all of them count from the margin.
  const values = (a(root, 'points') ?? '').trim().split(/[\s,]+/);
  const places = [
    ...['from', 'control1', 'control2', 'to'].flatMap((name) => a(root, name) ?? []),
    ...values.flatMap((one, at) => (at % 2 ? [`${values[at - 1]},${one}`] : [])),
  ].flatMap((value) => {
    const read = plain.read(value);
    return read ? [read] : [];
  });
  if (places.length > 1) {
    const [across, down] = [places.map(([left]) => left), places.map(([, top]) => top)];
    const origin = { x: Math.min(...across), y: Math.min(...down) };
    return {
      origin,
      left: x + origin.x,
      top: y + origin.y,
      width: Math.max(...across) - origin.x,
      height: Math.max(...down) - origin.y,
    };
  }
  // One side can be missing, such as that of a rule. A shape without either is not to be seen,
  // but its text is, in a box of an inch.
  if (!width && !height && !holdsText(root)) return null;
  const side = width || height ? 0 : 72;
  return { origin: { x, y }, left: x, top: y, width: width || side, height: height || side };
}

/**
 * The shape around a text box as vector parts, for an outline that is more than filled rings: a
 * scroll, a can or a ribbon has lines inside. Null when the story paints its outline itself.
 */
export function legacyTextboxChrome(
  host: OoxmlElement,
  root: OoxmlElement,
  story: TextboxStoryProjection,
  style: ReadonlyMap<string, string>,
  width: number,
  height: number
): VectorShapeProjection | null {
  if (story.legacyFrame?.outline?.kind !== 'polygon') return null;
  if (story.fillHex === null && story.strokeHex === null) return null;
  const [cx, cy] = [emu(width), emu(height)];
  const isPlain = legacyOutline(host, root, cx, cy).paths.every(
    ({ fill, stroke, subpaths }) =>
      fill === 'norm' && stroke && subpaths.every(({ closed }) => closed)
  );
  if (isPlain) return null;
  const flip = flipOf(style);
  const components = legacyOutlineComponents(
    host,
    root,
    { cx, cy },
    { ...inkOf(host, root), fillHex: story.fillHex, strokeHex: story.strokeHex },
    shapePointTransform({ cx, cy }, flip.x, flip.y, story.legacyFrame.rotationDegrees)
  );
  return components.length > 0 ? shapeOf(components, width, height) : null;
}

/** The members of `roots`, the shapes of one `w:pict`, in a drawing of `width` by `height` points. */
export function legacyMembers(
  roots: readonly OoxmlElement[],
  host: OoxmlElement,
  scale: Scale,
  width: number,
  height: number
): LegacyMembers {
  const out: Output = { host, components: [], texts: [], pictures: [], members: 0 };
  addMembers(roots, scale, { point: (point) => point, turn: 0, isMirrored: false }, 0, out);
  const { components, texts, pictures } = out;
  return {
    vectorShape: components.length ? shapeOf(components, width, height) : null,
    groupTextboxes: texts.length ? Object.freeze(texts) : null,
    groupPictures: Object.freeze(pictures),
  };
}

function shapeOf(
  components: readonly VectorShapeComponent[],
  width: number,
  height: number
): VectorShapeProjection {
  const only = components.length === 1 ? components[0] : undefined;
  return Object.freeze({
    extentEmu: Object.freeze({ cx: emu(width), cy: emu(height) }),
    subpathsEmu: components.flatMap(({ subpathsEmu }) => subpathsEmu),
    fillHex: only?.fillHex ?? null,
    fillAlpha: only?.fillAlpha ?? 1,
    strokeHex: only?.strokeHex ?? null,
    strokeAlpha: 1,
    strokeWidthEmu: only?.strokeWidthEmu ?? 0,
    components: Object.freeze(components),
    overflowVisible: true as const,
  });
}
