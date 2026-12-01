import type { FieldAwarePiece } from './field-pieces.ts';
import type { PendingLine } from './pending-line.ts';
import type { LineRecord, StyleSpanRecord } from './semantic-records.ts';

const geometry = new WeakMap<object, LiteralLineGeometry>();

/**
 * ECMA-376 Part 1, 17.3.3.31, w:t (CT_Text). One literal run owns the text between
 * these consecutive UTF-16 ends. Each end records its own x, advance, and font height.
 */
export class LiteralLineGeometry {
  private readonly boxes: number[] = [];
  left = Infinity;

  constructor(
    readonly piece: FieldAwarePiece,
    private readonly paragraphId: string,
    private readonly start: number
  ) {}

  append(end: number, x: number, width: number, height: number): void {
    this.boxes.push(end, x, width, height);
    this.left = Math.min(this.left, x);
  }

  get spanCount(): number {
    return this.boxes.length / 4;
  }

  get textLength(): number {
    return (this.boxes.at(-4) ?? this.start) - this.start;
  }

  spans(paragraphId = this.paragraphId, penX = 0, y = 0, closed = true): StyleSpanRecord[] {
    const spans: StyleSpanRecord[] = [];
    const { text, props, style, link, fontSlot } = this.piece;
    let start = this.start;
    let previousEnd = 0;
    for (let i = 0; i < this.boxes.length; i += 4) {
      const end = this.boxes[i]!;
      const x = this.boxes[i + 1]!;
      const width = this.boxes[i + 2]!;
      const height = this.boxes[i + 3]!;
      const gap = x - previousEnd;
      const word = text.slice(start, end);
      // A literal contains one separator between words. Only clipping gives that space its own box.
      spans.push({
        range: { paragraphId, start, end },
        text: word,
        props,
        style,
        box: { x: x + penX, y, width, height },
        ...(link ? { link } : {}),
        ...(fontSlot ? { fontSlot } : {}),
        ...(word === ' ' ? { lineEndWhitespace: true as const } : {}),
        ...(closed && i > 0 && gap > 0.001 ? { wrapAdvanceBefore: gap } : {}),
      });
      start = end;
      previousEnd = x + width;
    }
    return spans;
  }

  /** A reader can edit the ordinary span array. Its first read transfers ownership to that array. */
  attach(line: PendingLine, frozen: boolean): void {
    geometry.set(line, this);
    let materialized: StyleSpanRecord[] | undefined;
    const replace = (spans: StyleSpanRecord[]) => {
      geometry.delete(line);
      Object.defineProperty(line, 'spans', {
        value: spans,
        writable: true,
        configurable: true,
        enumerable: true,
      });
    };
    Object.defineProperty(line, 'spans', {
      enumerable: true,
      configurable: !frozen,
      ...(frozen ? {} : { set: replace }),
      get: () => {
        if (materialized) return materialized;
        materialized = this.spans();
        geometry.delete(line);
        if (frozen) {
          for (const span of materialized) {
            Object.freeze(span.box);
            Object.freeze(span);
          }
        } else {
          replace(materialized);
        }
        return materialized;
      },
    });
  }
}

export function literalLineGeometry(line: object): LiteralLineGeometry | undefined {
  return geometry.get(line);
}

export function freezeWithLiteralGeometry(
  retained: LiteralLineGeometry | undefined,
  line: PendingLine
): PendingLine {
  retained?.attach(line, true);
  return Object.freeze(line);
}

interface PlacedLiteral {
  readonly geometry: LiteralLineGeometry;
  readonly penX: number;
  spans?: StyleSpanRecord[];
}

const placements = new WeakMap<LineRecord, PlacedLiteral>();

/** Every box on this line belongs to this one source run and the published paragraph range. */
export function placedLiteral(line: LineRecord): LiteralLineGeometry | undefined {
  return placements.get(line)?.geometry;
}

/**
 * Publication targets for a lazy `placedLiteral` line without eagerly materializing `spans`.
 *
 * When the owning `LineRecord` is frozen, `readPlacedSpans` freezes each materialized span,
 * its `range`, its `box`, and the `spans` array on first read. Freezing the shared `piece`
 * metadata (`props`, `style`, `link`) plus any already-materialized `spans` therefore makes
 * every observable value recursively immutable without allocating spans for unread lines.
 */
export function placedLiteralPublicationTargets(line: LineRecord):
  | {
      readonly piece: FieldAwarePiece;
      readonly spans: StyleSpanRecord[] | undefined;
    }
  | undefined {
  const placement = placements.get(line);
  if (!placement) return undefined;
  return { piece: placement.geometry.piece, spans: placement.spans };
}

function replacePlacedSpans(this: LineRecord, spans: StyleSpanRecord[]): void {
  Object.defineProperty(this, 'spans', {
    value: spans,
    writable: true,
    configurable: true,
    enumerable: true,
  });
  placements.delete(this);
}

function readPlacedSpans(this: LineRecord): StyleSpanRecord[] {
  const placement = placements.get(this)!;
  if (placement.spans) return placement.spans;
  const spans = placement.geometry.spans(this.range.paragraphId, placement.penX, this.box.y);
  if (Object.isFrozen(this)) {
    for (const span of spans) {
      Object.freeze(span.range);
      Object.freeze(span.box);
      Object.freeze(span);
    }
    Object.freeze(spans);
    placement.spans = spans;
  } else {
    replacePlacedSpans.call(this, spans);
  }
  return spans;
}

const placedSpansProperty = {
  enumerable: true,
  configurable: true,
  get: readPlacedSpans,
  set: replacePlacedSpans,
};

export function retainPlacedLiteral(
  line: LineRecord,
  geometry: LiteralLineGeometry,
  penX: number
): void {
  placements.set(line, { geometry, penX });
  Object.defineProperty(line, 'spans', placedSpansProperty);
}
