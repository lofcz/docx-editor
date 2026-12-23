// The path language of VML (`v:shape/@path` and `v:shapetype/@path`, ECMA-376 Part 4, 19.1.2.19) as
// the commands of the shape geometry engine, curves and arcs included.
//
// A path has parts that end with `e`. Each has its own fill (`nf` switches it off) and outline
// (`ns`). Every number comes from the file: the tokens are bounded, and a command this reader does
// not know is skipped, so the rest of the outline still draws.

import type { GeometryCommand, GeometryPath } from './drawing-geometry-engine.ts';
import { vmlCoordinate, vmlOperands } from './legacy-vml-formulas.ts';

const MAX_PATH_LENGTH = 32_768;
const MAX_COMMANDS = 2048;
/** Geometry operands are whole numbers, so a coordinate keeps two places as hundredths. */
const HUNDREDTHS = 100;
/** VML angles count 65536 to a degree, DrawingML ones 60000. */
const ANGLE = 60_000 / 65_536;
const FULL_TURN = 360 * 60_000;
/** The control distance that makes a cubic a quarter of an ellipse. */
const QUARTER = (4 / 3) * (Math.SQRT2 - 1);

const VERBS = /n[fs]|a[etlr]|w[ar]|q[xyb]|h[a-i]|[a-z]/gi;
/** How many operands one step of a command takes. */
const OPERANDS: ReadonlyMap<string, number> = new Map([
  ['m', 2],
  ['t', 2],
  ['l', 2],
  ['r', 2],
  ['c', 6],
  ['v', 6],
  ['qx', 2],
  ['qy', 2],
  ['ae', 6],
  ['al', 6],
  ['at', 8],
  ['ar', 8],
  ['wa', 8],
  ['wr', 8],
]);

type Point = Readonly<{ x: number; y: number }>;

class PathWriter {
  readonly paths: GeometryPath[] = [];
  private commands: GeometryCommand[] = [];
  private fill = true;
  private stroke = true;
  private count = 0;
  private start: Point = { x: 0, y: 0 };
  private isOpen = false;
  pen: Point = { x: 0, y: 0 };

  constructor(
    private readonly size: readonly [number, number],
    private readonly origin: readonly [number, number]
  ) {}

  get isFull(): boolean {
    return this.count >= MAX_COMMANDS;
  }

  move(to: Point): void {
    this.push('M', [to]);
    this.start = this.pen = to;
    this.isOpen = true;
  }

  line(to: Point): void {
    this.open();
    this.push('L', [to]);
    this.pen = to;
  }

  cubic(first: Point, second: Point, to: Point): void {
    this.open();
    this.push('C', [first, second, to]);
    this.pen = to;
  }

  quadratic(control: Point, to: Point): void {
    this.open();
    this.push('Q', [control, to]);
    this.pen = to;
  }

  /** An arc of the ellipse around `centre`, from an angle through a sweep, clockwise on the page. */
  arc(centre: Point, rx: number, ry: number, from: number, sweep: number, joins: boolean): void {
    const at = (angle: number): Point => {
      const turn = (angle / 60_000) * (Math.PI / 180);
      const t = Math.atan2(rx * Math.sin(turn), ry * Math.cos(turn));
      return { x: centre.x + rx * Math.cos(t), y: centre.y + ry * Math.sin(t) };
    };
    if (!(rx > 0 && ry > 0)) return;
    if (joins && this.isOpen) this.line(at(from));
    else this.move(at(from));
    const args = [rx * HUNDREDTHS, ry * HUNDREDTHS, from, sweep].map((n) => String(Math.round(n)));
    this.write({ op: 'A', args } as unknown as GeometryCommand);
    this.pen = at(from + sweep);
  }

  close(): void {
    if (!this.isOpen) return;
    this.write({ op: 'Z', args: [] });
    this.pen = this.start;
    this.isOpen = false;
  }

  hide(what: 'fill' | 'stroke'): void {
    this[what] = false;
  }

  /** The part ends here. The next one starts with its own fill and outline. */
  end(): void {
    const [width, height] = this.size;
    if (this.commands.length > 1)
      this.paths.push({
        width: Math.max(1, Math.round(width * HUNDREDTHS)),
        height: Math.max(1, Math.round(height * HUNDREDTHS)),
        fill: this.fill ? 'norm' : 'none',
        stroke: this.stroke,
        commands: this.commands,
      });
    this.commands = [];
    this.fill = this.stroke = true;
    this.isOpen = false;
  }

  private open(): void {
    if (!this.isOpen) this.move(this.pen);
  }

  private push(op: 'M' | 'L' | 'C' | 'Q', points: readonly Point[]): void {
    const args = points.flatMap(({ x, y }) => [
      String(Math.round((x - this.origin[0]) * HUNDREDTHS)),
      String(Math.round((y - this.origin[1]) * HUNDREDTHS)),
    ]);
    this.write({ op, args } as unknown as GeometryCommand);
  }

  private write(command: GeometryCommand): void {
    this.count += 1;
    if (!this.isFull) this.commands.push(command);
  }
}

/** The clockwise angle from the centre to a point, in sixty-thousandths of a degree. */
const angleTo = (centre: Point, { x, y }: Point): number =>
  (Math.atan2(y - centre.y, x - centre.x) * 180 * 60_000) / Math.PI;

/** `at`, `ar`, `wa`, `wr`: the ellipse in a box, between the rays through two points. */
function boxedArc(out: PathWriter, verb: string, n: readonly number[]): void {
  const centre = { x: (n[0]! + n[2]!) / 2, y: (n[1]! + n[3]!) / 2 };
  const from = angleTo(centre, { x: n[4]!, y: n[5]! });
  const to = angleTo(centre, { x: n[6]!, y: n[7]! });
  const isClockwise = verb.startsWith('w');
  const turn = (((isClockwise ? to - from : from - to) % FULL_TURN) + FULL_TURN) % FULL_TURN;
  // Two equal rays go all the way round.
  const sweep = (turn < 1 ? FULL_TURN : turn) * (isClockwise ? 1 : -1);
  const [rx, ry] = [Math.abs(n[2]! - n[0]!) / 2, Math.abs(n[3]! - n[1]!) / 2];
  out.arc(centre, rx, ry, from, sweep, verb === 'at' || verb === 'wa');
}

function step(out: PathWriter, verb: string, n: readonly number[], index: number): void {
  const { pen } = out;
  const at = (place: number): Point => ({ x: n[place]!, y: n[place + 1]! });
  const by = (place: number): Point => ({ x: pen.x + n[place]!, y: pen.y + n[place + 1]! });
  switch (verb) {
    case 'm':
      return out.move(at(0));
    case 't':
      return out.move(by(0));
    case 'l':
      return out.line(at(0));
    case 'r':
      return out.line(by(0));
    case 'c':
      return out.cubic(at(0), at(2), at(4));
    case 'v':
      return out.cubic(by(0), by(2), by(4));
    case 'qx':
    case 'qy': {
      // A quarter of an ellipse. Further points take turns between the two directions.
      const to = at(0);
      const [dx, dy] = [(to.x - pen.x) * QUARTER, (to.y - pen.y) * QUARTER];
      return (verb === 'qx') === (index % 2 === 0)
        ? out.cubic({ x: pen.x + dx, y: pen.y }, { x: to.x, y: to.y - dy }, to)
        : out.cubic({ x: pen.x, y: pen.y + dy }, { x: to.x - dx, y: to.y }, to);
    }
    case 'ae':
    case 'al':
      return out.arc(at(0), n[2]!, n[3]!, n[4]! * ANGLE, n[5]! * ANGLE, verb === 'ae');
    default:
      return boxedArc(out, verb, n);
  }
}

/** `qb`: control points with a point of the curve between each two, and the end. */
function spline(out: PathWriter, points: readonly Point[]): void {
  for (let index = 0; index + 1 < points.length; index += 1) {
    const [control, next] = [points[index]!, points[index + 1]!];
    const isLast = index + 2 === points.length;
    out.quadratic(
      control,
      isLast ? next : { x: (control.x + next.x) / 2, y: (control.y + next.y) / 2 }
    );
  }
}

/**
 * The parts of a VML path in the coordinate space `origin` and `size` give, or null when it draws
 * nothing. `formulas` are the values that `@n` names.
 */
export function vmlPathGeometry(
  path: string,
  formulas: readonly number[],
  size: readonly [number, number],
  origin: readonly [number, number]
): readonly GeometryPath[] | null {
  if (path.length > MAX_PATH_LENGTH) return null;
  const out = new PathWriter(size, origin);
  for (const run of path.matchAll(/([a-z]+)([^a-z]*)/gi)) {
    const verbs = run[1]!.toLowerCase().match(VERBS) ?? [];
    for (const [place, verb] of verbs.entries()) {
      if (out.isFull) break;
      // Commands that run together share no operands: they belong to the last one.
      const operands = place === verbs.length - 1 ? vmlOperands(run[2]!) : [];
      const numbers = operands.map((token) => {
        const value = vmlCoordinate(token, formulas);
        return Number.isFinite(value) ? value : 0;
      });
      const arity = OPERANDS.get(verb);
      if (verb === 'x') out.close();
      else if (verb === 'e') out.end();
      else if (verb === 'nf') out.hide('fill');
      else if (verb === 'ns') out.hide('stroke');
      else if (verb === 'qb')
        spline(
          out,
          Array.from({ length: Math.floor(numbers.length / 2) }, (_, index) => ({
            x: numbers[2 * index]!,
            y: numbers[2 * index + 1]!,
          }))
        );
      else if (arity !== undefined) {
        // Omitted operands at the end are 0, as in `m` for the origin.
        const steps = Math.max(1, Math.ceil(numbers.length / arity));
        for (let index = 0; index < steps && !out.isFull; index += 1) {
          const own = numbers.slice(index * arity, (index + 1) * arity);
          while (own.length < arity) own.push(0);
          step(out, verb, own, index);
        }
      }
    }
  }
  out.end();
  return out.paths.length > 0 ? out.paths : null;
}
