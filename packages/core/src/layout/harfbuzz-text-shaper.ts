// This optional entry runs only after a host requests shaping. Import the
// public contract from the layout entry so bundlers share it with the editor.
// Keep structural font validation available before this module loads.

import { standInCheckboxMetrics } from './font-fallback-rules.ts';
import { fontUnitsConverter, exactFontUnitsConverter } from './harfbuzz-font-units.ts';
import {
  assertValidatedResolvedFont,
  trustedFontBytes,
  trustedFontTableTags,
  trustedFontVariationAxes,
  type ResolvedFont,
} from './font-resource.ts';
import { fontHasSymbolCmap, toSymbolCmapText } from './symbol-cmap.ts';
import { fontVariationCoordinates } from './font-variation-axes.ts';
import { unkernedTextRanges } from './run-kerning.ts';
import { hasSoundMark, spacedSoundMarks, withSpacingSoundMarks } from './sound-mark-spacing.ts';
import {
  createShapingEnvironment,
  type ShapingEnvironment,
  fixedPoint,
  MAX_SHAPING_CONTEXT,
  markFacePreservingShaper,
  type GlyphOutline,
  type ShapeInput,
  type ShapedCluster,
  type ShapedGlyph,
  type ShapedRun,
} from './shaped-run.ts';
import { ShapeCacheKeys } from './shape-cache-key.ts';
import { ParagraphCacheLru } from './paragraph-cache-lru.ts';
import { HarfBuzzFaceCache } from './harfbuzz-face-cache.ts';
import { REQUIRED_TABLES } from './harfbuzz-shaper.ts';
import {
  HARFBUZZ_SHAPING_LIBRARY,
  HarfBuzzShapingError,
  type HarfBuzzTextShaper,
  type HarfBuzzTextShaperOptions,
  type HarfBuzzTextShaperInstrumentation,
} from './index.ts';

type HarfBuzzModule = typeof import('harfbuzzjs');
type HarfBuzzBlob = InstanceType<HarfBuzzModule['Blob']>;
type HarfBuzzBuffer = InstanceType<HarfBuzzModule['Buffer']>;
type HarfBuzzFace = InstanceType<HarfBuzzModule['Face']>;
type HarfBuzzFont = InstanceType<HarfBuzzModule['Font']>;

const DEFAULT_MAX_FONT_BYTES = 16 * 1024 * 1024;
const DEFAULT_MAX_INPUT_UTF16 = 1_000_000;
const DEFAULT_MAX_CODEPOINTS = 1_000_000;
const DEFAULT_MAX_GLYPHS = 1_000_000;
const DEFAULT_MAX_CACHED_FACES = 4;
const DEFAULT_MAX_CACHED_SHAPES = 512;
const DEFAULT_MAX_OUTLINE_BYTES = 1024 * 1024;
const DEFAULT_MAX_CACHED_OUTLINE_BYTES = 16 * 1024 * 1024;
const DEFAULT_MAX_SHAPED_RUN_BYTES = 32 * 1024 * 1024;
const DEFAULT_MAX_CACHED_SHAPE_BYTES = 64 * 1024 * 1024;
const HARD_MAX_FONT_BYTES = 64 * 1024 * 1024;
const HARD_MAX_INPUT_UTF16 = 1_000_000;
const HARD_MAX_CODEPOINTS = 1_000_000;
const HARD_MAX_GLYPHS = 1_000_000;
const HARD_MAX_CACHED_FACES = 64;
const HARD_MAX_CACHED_SHAPES = 4096;
const HARD_MAX_OUTLINE_BYTES = 4 * 1024 * 1024;
const HARD_MAX_CACHED_OUTLINE_BYTES = 64 * 1024 * 1024;
const HARD_MAX_SHAPED_RUN_BYTES = 64 * 1024 * 1024;
const HARD_MAX_CACHED_SHAPE_BYTES = 256 * 1024 * 1024;
/** `HB_GLYPH_FLAG_UNSAFE_TO_BREAK` and `HB_GLYPH_FLAG_UNSAFE_TO_CONCAT`. */
const UNSAFE_TO_BREAK = 1;
const UNSAFE_TO_CONCAT = 2;
const COLOR_TABLES = new Set(['COLR', 'CPAL', 'CBDT', 'CBLC', 'sbix', 'SVG ']);
/**
 * The cache-key suffix of a variation instance: empty for a static face, else `@tag=value` for
 * each axis. `@` never occurs in a face identity (`hash#faceIndex`).
 */
const instanceSuffix = (coordinates: readonly (readonly [string, number])[]): string =>
  coordinates.map(([tag, value]) => `@${tag}=${value}`).join('');

const assertPositiveLimit = (value: number, name: string, hardMaximum: number): number => {
  if (!Number.isSafeInteger(value) || value <= 0 || value > hardMaximum) {
    throw new RangeError(`${name} must be a positive safe integer no greater than ${hardMaximum}`);
  }
  return value;
};

const clustersFromGlyphs = (
  text: string,
  glyphs: readonly ShapedGlyph[],
  direction: 'ltr' | 'rtl'
): readonly ShapedCluster[] => {
  if (glyphs.length === 0) return Object.freeze([]);
  // MONOTONE_CHARACTERS keeps equal clusters together and orders their starts by direction.
  // Adjacent groups therefore give logical ends without a set, sort, or per-cluster slice.
  const clusters: ShapedCluster[] = [];
  let glyphStart = 0;
  while (glyphStart < glyphs.length) {
    const textStart = glyphs[glyphStart]!.cluster;
    let glyphEnd = glyphStart + 1;
    let advance = glyphs[glyphStart]!.advanceX as number;
    while (glyphEnd < glyphs.length && glyphs[glyphEnd]!.cluster === textStart) {
      advance += glyphs[glyphEnd]!.advanceX;
      glyphEnd += 1;
    }
    const safeAdvance = fixedPoint(advance);
    const textEnd =
      direction === 'rtl'
        ? (glyphs[glyphStart - 1]?.cluster ?? text.length)
        : (glyphs[glyphEnd]?.cluster ?? text.length);
    if (textEnd <= textStart || textEnd > text.length)
      throw new RangeError('Shaped cluster range is invalid');
    clusters.push(
      Object.freeze({
        textStart,
        textEnd,
        glyphStart,
        glyphEnd,
        advance: safeAdvance,
        caretEdges: Object.freeze([fixedPoint(0), safeAdvance]),
        fontSpan: 0,
      })
    );
    glyphStart = glyphEnd;
  }
  return Object.freeze(clusters);
};

interface ActiveHarfBuzzFont {
  /** The face identity, plus the variation instance of a variable face (`instanceSuffix`). */
  readonly identity: string;
  readonly blob: HarfBuzzBlob;
  readonly face: HarfBuzzFace;
  readonly font: HarfBuzzFont;
  readonly unitsPerEm: number;
  readonly byteLength: number;
}

const OBJECT_OVERHEAD_BYTES = 64;
const REFERENCE_BYTES = 8;
const NUMBER_STORAGE_BYTES = 8;
const ARRAY_OVERHEAD_BYTES = 32;
const MAP_ENTRY_OVERHEAD_BYTES = OBJECT_OVERHEAD_BYTES + 2 * REFERENCE_BYTES;
const CACHED_OUTLINE_WRAPPER_BYTES = OBJECT_OVERHEAD_BYTES + REFERENCE_BYTES + NUMBER_STORAGE_BYTES;
// The LRU node holds the key, value, two links, byte count and two generation numbers.
const CACHED_SHAPE_WRAPPER_BYTES =
  OBJECT_OVERHEAD_BYTES + 4 * REFERENCE_BYTES + 3 * NUMBER_STORAGE_BYTES;
const OUTLINE_OBJECT_BYTES = OBJECT_OVERHEAD_BYTES + REFERENCE_BYTES + NUMBER_STORAGE_BYTES;
const SHAPED_RUN_OBJECT_BYTES = OBJECT_OVERHEAD_BYTES + 8 * REFERENCE_BYTES;
const GLYPH_OBJECT_BYTES = OBJECT_OVERHEAD_BYTES + 8 * NUMBER_STORAGE_BYTES + REFERENCE_BYTES;
const CLUSTER_OBJECT_BYTES = OBJECT_OVERHEAD_BYTES + 6 * NUMBER_STORAGE_BYTES + REFERENCE_BYTES;
const FONT_SPAN_OBJECT_BYTES =
  OBJECT_OVERHEAD_BYTES + 3 * NUMBER_STORAGE_BYTES + 2 * REFERENCE_BYTES;
const METRICS_OBJECT_BYTES = OBJECT_OVERHEAD_BYTES + 3 * NUMBER_STORAGE_BYTES;

const stringStorageBytes = (value: string): number =>
  OBJECT_OVERHEAD_BYTES + value.length * Uint16Array.BYTES_PER_ELEMENT;

const outlineStorageBytes = (path: string): number =>
  OUTLINE_OBJECT_BYTES + stringStorageBytes(path);

const arrayStorageBytes = (length: number): number =>
  ARRAY_OVERHEAD_BYTES + length * REFERENCE_BYTES;

const outlineCacheEntryStorageBytes = (key: string, path: string): number =>
  MAP_ENTRY_OVERHEAD_BYTES +
  stringStorageBytes(key) +
  CACHED_OUTLINE_WRAPPER_BYTES +
  outlineStorageBytes(path);

const conservativeCandidateRunBytes = (text: string): number =>
  SHAPED_RUN_OBJECT_BYTES +
  stringStorageBytes(text) +
  arrayStorageBytes(text.length) +
  text.length * GLYPH_OBJECT_BYTES;

// The native shaper emits exactly two caret edges per cluster and interns outlines by glyph ID.
const shapedRunStorageBytes = (
  run: ShapedRun,
  outlines: ReadonlyMap<number, GlyphOutline>
): number => {
  let outlineBytes = 0;
  for (const outline of outlines.values()) outlineBytes += outlineStorageBytes(outline.path);
  return (
    SHAPED_RUN_OBJECT_BYTES +
    stringStorageBytes(run.text) +
    arrayStorageBytes(run.glyphs.length) +
    run.glyphs.length * GLYPH_OBJECT_BYTES +
    arrayStorageBytes(run.clusters.length) +
    run.clusters.length * CLUSTER_OBJECT_BYTES +
    run.clusters.length * arrayStorageBytes(2) +
    arrayStorageBytes(run.fontSpans.length) +
    run.fontSpans.length * FONT_SPAN_OBJECT_BYTES +
    (run.exactAdvancesX === undefined
      ? 0
      : ARRAY_OVERHEAD_BYTES + run.exactAdvancesX.length * NUMBER_STORAGE_BYTES) +
    METRICS_OBJECT_BYTES +
    outlineBytes
  );
};

const shapeCacheEntryStorageBytes = (key: string, retainedRunBytes: number): number =>
  MAP_ENTRY_OVERHEAD_BYTES +
  stringStorageBytes(key) +
  CACHED_SHAPE_WRAPPER_BYTES +
  retainedRunBytes;

interface CachedOutline {
  readonly outline: GlyphOutline;
  readonly bytes: number;
  readonly identity: string;
  readonly glyphId: number;
}

export class ProductionHarfBuzzTextShaper implements HarfBuzzTextShaper {
  readonly #harfBuzz: HarfBuzzModule;
  readonly #maxFontBytes: number;
  readonly #maxInputUtf16: number;
  readonly #maxCodepoints: number;
  readonly #maxGlyphs: number;
  readonly #maxCachedShapes: number;
  readonly #maxOutlineBytes: number;
  readonly #maxCachedOutlineBytes: number;
  readonly #maxShapedRunBytes: number;
  readonly #maxCachedShapeBytes: number;
  readonly #instrumentation: HarfBuzzTextShaperInstrumentation | undefined;
  readonly #faces: HarfBuzzFaceCache<ActiveHarfBuzzFont>;
  readonly #outlines = new Map<string, Map<number, CachedOutline>>();
  readonly #outlineLru = new Map<CachedOutline, undefined>();
  // A long export revisits w:t (CT_Text, ECMA-376 Part 1 §17.3.3.31) during
  // paint. Keep the oldest run directly accessible even after many evictions.
  readonly #shapeResults = new ParagraphCacheLru<ShapedRun>();
  readonly #features = new WeakMap<
    ShapingEnvironment['features'],
    InstanceType<HarfBuzzModule['Feature']>[]
  >();
  readonly #keys = new ShapeCacheKeys(() => {
    this.#shapeResults.clear();
    this.#instrumentation?.onShapeCacheEvent?.(
      Object.freeze({ kind: 'cleared', retainedBytes: 0 })
    );
  });
  /** Faces with outlines to measure and embed. */
  readonly #drawable = new WeakSet<ResolvedFont>();
  /** The characters asked about, by environment: null for one that shapes with its neighbours. */
  readonly #own = new WeakMap<
    ShapingEnvironment,
    Map<string, { readonly units: number; readonly perEm: number } | null>
  >();
  #outlineBytes = 0;
  #buffer: HarfBuzzBuffer | undefined;

  constructor(harfBuzz: HarfBuzzModule, options: HarfBuzzTextShaperOptions) {
    // It refuses a fallback order, so every run it shapes is in the environment's face.
    markFacePreservingShaper(this);
    this.#harfBuzz = harfBuzz;
    this.#maxFontBytes = assertPositiveLimit(
      options.maxFontBytes ?? DEFAULT_MAX_FONT_BYTES,
      'maximum font bytes',
      HARD_MAX_FONT_BYTES
    );
    this.#maxInputUtf16 = assertPositiveLimit(
      options.maxInputUtf16 ?? DEFAULT_MAX_INPUT_UTF16,
      'maximum input UTF-16 code units',
      HARD_MAX_INPUT_UTF16
    );
    this.#maxCodepoints = assertPositiveLimit(
      options.maxCodepoints ?? DEFAULT_MAX_CODEPOINTS,
      'maximum input code points',
      HARD_MAX_CODEPOINTS
    );
    this.#maxGlyphs = assertPositiveLimit(
      options.maxGlyphs ?? DEFAULT_MAX_GLYPHS,
      'maximum shaped glyphs',
      HARD_MAX_GLYPHS
    );
    this.#faces = new HarfBuzzFaceCache(
      assertPositiveLimit(
        options.maxCachedFaces ?? DEFAULT_MAX_CACHED_FACES,
        'maximum cached faces',
        HARD_MAX_CACHED_FACES
      ),
      assertPositiveLimit(
        options.maxCachedFontBytes ?? 64 * 1024 * 1024,
        'maximum cached font bytes',
        64 * 1024 * 1024
      ),
      options.instrumentation?.onFaceCacheEvent
    );
    this.#maxCachedShapes = assertPositiveLimit(
      options.maxCachedShapes ?? DEFAULT_MAX_CACHED_SHAPES,
      'maximum cached shape results',
      HARD_MAX_CACHED_SHAPES
    );
    this.#maxOutlineBytes = assertPositiveLimit(
      options.maxOutlineBytes ?? DEFAULT_MAX_OUTLINE_BYTES,
      'maximum outline bytes',
      HARD_MAX_OUTLINE_BYTES
    );
    this.#maxCachedOutlineBytes = assertPositiveLimit(
      options.maxCachedOutlineBytes ?? DEFAULT_MAX_CACHED_OUTLINE_BYTES,
      'maximum cached outline bytes',
      HARD_MAX_CACHED_OUTLINE_BYTES
    );
    this.#maxShapedRunBytes = assertPositiveLimit(
      options.maxShapedRunBytes ?? DEFAULT_MAX_SHAPED_RUN_BYTES,
      'maximum shaped run bytes',
      HARD_MAX_SHAPED_RUN_BYTES
    );
    this.#maxCachedShapeBytes = assertPositiveLimit(
      options.maxCachedShapeBytes ?? DEFAULT_MAX_CACHED_SHAPE_BYTES,
      'maximum cached shape bytes',
      HARD_MAX_CACHED_SHAPE_BYTES
    );
    this.#instrumentation = options.instrumentation;
    this.#buffer = new this.#harfBuzz.Buffer();
  }

  dispose(): void {
    this.#faces.clear();
    this.#outlines.clear();
    this.#outlineLru.clear();
    this.#shapeResults.clear();
    this.#keys.clear();
    this.#outlineBytes = 0;
    this.#instrumentation?.onOutlineCacheEvent?.(
      Object.freeze({ kind: 'cleared', retainedBytes: 0 })
    );
    this.#instrumentation?.onShapeCacheEvent?.(
      Object.freeze({ kind: 'cleared', retainedBytes: 0 })
    );
    this.#buffer = undefined;
  }

  #loadFont(fontResource: ResolvedFont, bytes: Uint8Array): ActiveHarfBuzzFont {
    // A variable face shapes at the instance that answers its request. Each instance is its own
    // cache entry, so outlines and metrics of one weight never answer for another.
    const coordinates = fontVariationCoordinates(
      trustedFontVariationAxes(fontResource),
      fontResource.request
    );
    const identity = fontResource.identity + instanceSuffix(coordinates);
    const cached = this.#faces.hit(identity);
    if (cached) return cached;
    const tags = trustedFontTableTags(fontResource);
    for (const required of REQUIRED_TABLES) {
      if (!tags.has(required)) {
        throw new HarfBuzzShapingError('malformedFont', {
          diagnostic: `missing required ${required} table`,
        });
      }
    }
    // Another instance of the same face shares its blob and face; only the font differs.
    const sibling = coordinates.length > 0 ? this.#faces.sibling(fontResource.identity) : undefined;
    if (!sibling) this.#instrumentation?.onByteCopy?.();
    // HarfBuzz copies the view into WASM memory before returning. No staging copy is needed.
    const blob = sibling?.blob ?? new this.#harfBuzz.Blob(bytes);
    const face = sibling?.face ?? new this.#harfBuzz.Face(blob, fontResource.faceIndex);
    const font = new this.#harfBuzz.Font(face);
    if (coordinates.length > 0) {
      const variations = coordinates.map(([tag, value]) =>
        this.#harfBuzz.Variation.fromString(`${tag}=${value}`)
      );
      if (variations.some((variation) => variation === undefined)) {
        throw new HarfBuzzShapingError('malformedFont', {
          diagnostic: 'invalid variation coordinates',
        });
      }
      font.setVariations(variations as NonNullable<(typeof variations)[number]>[]);
    }
    const metrics = font.hExtents();
    if (
      !Number.isSafeInteger(face.upem) ||
      face.upem <= 0 ||
      !Number.isSafeInteger(metrics.ascender) ||
      !Number.isSafeInteger(metrics.descender) ||
      !Number.isSafeInteger(metrics.lineGap)
    ) {
      throw new HarfBuzzShapingError('malformedFont', {
        diagnostic: 'invalid font units or horizontal metrics',
      });
    }
    font.setScale(face.upem, face.upem);
    const active = {
      identity,
      blob,
      face,
      font,
      unitsPerEm: face.upem,
      byteLength: bytes.byteLength,
    };
    // The instances of one face share its bytes: the budget counts them once.
    this.#faces.admit(active);
    return active;
  }

  #outline(active: ActiveHarfBuzzFont, glyphId: number): GlyphOutline {
    // Explicit variation axes are refused before shaping, and the identity of an active font
    // names its variation instance. That identity and the glyph id therefore identify an
    // outline without serializing the font identity for each lookup.
    const cached = this.#outlines.get(active.identity)?.get(glyphId);
    if (cached) {
      this.#outlineLru.delete(cached);
      this.#outlineLru.set(cached, undefined);
      this.#instrumentation?.onOutlineCacheEvent?.(
        Object.freeze({ kind: 'hit', retainedBytes: this.#outlineBytes })
      );
      return cached.outline;
    }

    this.#instrumentation?.onOutlinePathCall?.();
    const path = active.font.glyphToPath(glyphId);
    const outlineBytes = outlineStorageBytes(path);
    if (outlineBytes > this.#maxOutlineBytes) {
      throw new HarfBuzzShapingError('outlineOverLimit', {
        limit: this.#maxOutlineBytes,
        actual: outlineBytes,
      });
    }
    const outline = Object.freeze({ path, unitsPerEm: active.unitsPerEm });
    // Charge the face key and both indexes to each entry, including singleton face maps.
    const bytes =
      outlineCacheEntryStorageBytes(active.identity, path) +
      3 * MAP_ENTRY_OVERHEAD_BYTES +
      2 * NUMBER_STORAGE_BYTES;
    if (bytes > this.#maxCachedOutlineBytes) {
      this.#instrumentation?.onOutlineCacheEvent?.(
        Object.freeze({ kind: 'skipped', retainedBytes: this.#outlineBytes })
      );
      return outline;
    }
    while (this.#outlineBytes + bytes > this.#maxCachedOutlineBytes) {
      const evicted = this.#outlineLru.keys().next().value;
      if (evicted === undefined) break;
      this.#outlineLru.delete(evicted);
      const byGlyph = this.#outlines.get(evicted.identity)!;
      byGlyph.delete(evicted.glyphId);
      if (byGlyph.size === 0) this.#outlines.delete(evicted.identity);
      this.#outlineBytes -= evicted.bytes;
      this.#instrumentation?.onOutlineCacheEvent?.(
        Object.freeze({ kind: 'evicted', retainedBytes: this.#outlineBytes })
      );
    }
    let byGlyph = this.#outlines.get(active.identity);
    if (!byGlyph) this.#outlines.set(active.identity, (byGlyph = new Map()));
    const entry = { outline, bytes, identity: active.identity, glyphId };
    byGlyph.set(glyphId, entry);
    this.#outlineLru.set(entry, undefined);
    this.#outlineBytes += bytes;
    this.#instrumentation?.onOutlineCacheEvent?.(
      Object.freeze({ kind: 'created', retainedBytes: this.#outlineBytes })
    );
    return outline;
  }

  #assertTextBudget(text: string): void {
    if (text.length > this.#maxInputUtf16) {
      throw new HarfBuzzShapingError('textOverLimit', {
        limit: this.#maxInputUtf16,
        actual: text.length,
      });
    }
    if (text.length <= this.#maxCodepoints) return;
    let codePoints = 0;
    for (let offset = 0; offset < text.length;) {
      const codePoint = text.codePointAt(offset)!;
      offset += codePoint > 0xffff ? 2 : 1;
      codePoints += 1;
      if (codePoints > this.#maxCodepoints) {
        throw new HarfBuzzShapingError('codepointsOverLimit', {
          limit: this.#maxCodepoints,
          actual: codePoints,
        });
      }
    }
  }

  /** The request as values that a callback cannot change while it is shaped. */
  #admit(request: ShapeInput): {
    readonly input: ShapeInput;
    readonly environment: ShapingEnvironment;
  } {
    if (!this.#buffer) throw new HarfBuzzShapingError('disposed');
    // Use the same values for validation, the cache key, and the frozen run even if an
    // instrumentation callback changes the caller's request during shaping.
    const { text, environment: source, fontSizeHalfPoints, bidiLevel, context } = request;
    const input: ShapeInput = {
      text,
      environment: source,
      fontSizeHalfPoints,
      bidiLevel,
      ...(context ? { context: { before: context.before, after: context.after } } : {}),
    };
    assertValidatedResolvedFont(input.environment.font);
    if (input.environment.font.byteLength > this.#maxFontBytes) {
      throw new HarfBuzzShapingError('fontOverLimit', {
        limit: this.#maxFontBytes,
        actual: input.environment.font.byteLength,
      });
    }
    this.#assertTextBudget(text);
    const candidateBytes = conservativeCandidateRunBytes(text);
    if (candidateBytes > this.#maxShapedRunBytes) {
      throw new HarfBuzzShapingError('shapedRunOverLimit', {
        limit: this.#maxShapedRunBytes,
        actual: candidateBytes,
      });
    }
    return { input, environment: createShapingEnvironment(input.environment) };
  }

  /** The bytes of a face that this shaper can shape with. */
  #shapableBytes(input: ShapeInput, environment: ShapingEnvironment): Uint8Array {
    if (
      environment.shapingLibrary.name !== HARFBUZZ_SHAPING_LIBRARY.name ||
      environment.shapingLibrary.version !== HARFBUZZ_SHAPING_LIBRARY.version
    ) {
      throw new HarfBuzzShapingError('shapingLibraryMismatch');
    }
    if (environment.normalization !== 'none') {
      throw new HarfBuzzShapingError('unsupportedNormalization');
    }
    if (
      !Number.isSafeInteger(input.bidiLevel) ||
      input.bidiLevel < 0 ||
      ((input.bidiLevel & 1) === 1) !== (environment.direction === 'rtl')
    ) {
      throw new HarfBuzzShapingError('invalidBidiLevel');
    }
    if (Object.keys(environment.variationAxes).length > 0) {
      throw new HarfBuzzShapingError('unsupportedVariationAxes');
    }
    if (environment.fallbackOrder.length > 0) {
      throw new HarfBuzzShapingError('unsupportedFallback');
    }
    const bytes = trustedFontBytes(environment.font);
    // A color face shapes like any other when it also carries outlines: the export writer
    // paints its COLR layers itself, and a browser draws them from the same face. A face
    // whose color glyphs are bitmaps or SVG alone, with no outline table, has no ink this
    // engine can measure or embed, and stays refused.
    if (!this.#drawable.has(environment.font)) {
      const tags = trustedFontTableTags(environment.font);
      const inColor = [...COLOR_TABLES].some((tag) => tags.has(tag));
      if (inColor && !tags.has('glyf') && !tags.has('CFF '))
        throw new HarfBuzzShapingError('unsupportedColorFont');
      this.#drawable.add(environment.font);
    }
    return bytes;
  }

  /** Shape the text of a request. Positions are in font units. */
  #glyphs(input: ShapeInput, environment: ShapingEnvironment, bytes: Uint8Array, flags = 0) {
    const { text } = input;
    const before = input.context?.before ?? '';
    const after = input.context?.after ?? '';
    const limit = MAX_SHAPING_CONTEXT;
    const actual = Math.max(String(before).length, String(after).length);
    if (typeof before !== 'string' || typeof after !== 'string' || actual > limit)
      throw new HarfBuzzShapingError('textOverLimit', { limit, actual });

    const active = this.#loadFont(environment.font, bytes);
    const { face, font } = active;
    const buffer = this.#buffer!;
    buffer.reset();
    // Context is read for contextual forms and never shaped. HarfBuzz reports clusters as
    // offsets into the whole string, so they shift back by the leading context below.
    // A symbol cmap face answers a plain byte at U+F000 plus the code (`symbol-cmap.ts`).
    const symbolText = fontHasSymbolCmap(environment.font, bytes) ? toSymbolCmapText : String;
    const shapedText = before + text + after;
    // A face that draws a sound mark in its own cell shapes it as its spacing form.
    const soundMarks = hasSoundMark(shapedText) ? spacedSoundMarks(active) : undefined;
    const mapped = (value: string) =>
      symbolText(soundMarks ? withSpacingSoundMarks(value, soundMarks) : value);
    if (before || after) buffer.addText(mapped(before + text + after), before.length, text.length);
    else buffer.addText(mapped(text));
    buffer.setDirection(
      environment.direction === 'rtl' ? this.#harfBuzz.Direction.RTL : this.#harfBuzz.Direction.LTR
    );
    buffer.setScript(environment.script);
    buffer.setLanguage(environment.language);
    buffer.setClusterLevel(this.#harfBuzz.ClusterLevel.MONOTONE_CHARACTERS);
    if (flags) buffer.setFlags(flags);
    // Only the frozen feature settings can be shared. The w:kern exceptions
    // (CT_HpsMeasure, ECMA-376 Part 1 §17.3.2.19) belong to this text alone.
    let features = this.#features.get(environment.features);
    if (!features) {
      features = Object.entries(environment.features).map(
        ([tag, value]) => new this.#harfBuzz.Feature(tag, value)
      );
      this.#features.set(environment.features, features);
    }
    // Pair kerning leaves full-width East Asian text alone; Latin text in the run still kerns.
    // Clusters count from the start of the shaped context, so the ranges do too.
    if ((environment.features.kern ?? 1) !== 0) {
      const ranges = unkernedTextRanges(shapedText);
      if (ranges.length > 0) features = features.slice();
      for (const [start, end] of ranges)
        features.push(new this.#harfBuzz.Feature('kern', 0, start, end));
    }
    this.#instrumentation?.onShapeCall?.();
    this.#harfBuzz.shape(font, buffer, features);
    const glyphCount = buffer.getLength();
    if (glyphCount > this.#maxGlyphs) {
      throw new HarfBuzzShapingError('glyphOverLimit', {
        limit: this.#maxGlyphs,
        actual: glyphCount,
      });
    }
    // The combined getter defines internal metadata properties on every glyph.
    // Layout only needs glyph identities and positions, available without those properties.
    const infos = buffer.getGlyphInfos();
    const positions = buffer.getGlyphPositions();

    const boxes = standInCheckboxMetrics(environment.font.substitution);
    /** The advance of a glyph, and the mark that it stands for. */
    const advanceOf = (glyph: { readonly cluster: number }, index: number) => {
      const position = positions[index];
      // The face's own mark glyph and advance replace the spacing form it was shaped as.
      const soundMark = soundMarks?.get(shapedText.charCodeAt(glyph.cluster));
      const native = soundMark?.advance ?? position?.xAdvance ?? 0;
      // Keep w:t (CT_Text, ECMA-376 Part 1 §17.3.3.31) selection and wrap widths together.
      const xAdvance =
        boxes &&
        face.upem === boxes.unitsPerEm &&
        native === boxes.nativeAdvance &&
        boxes.codePoints.includes(shapedText.charCodeAt(glyph.cluster))
          ? boxes.advance
          : native;
      return { soundMark, xAdvance };
    };
    const convert = fontUnitsConverter(
      face.upem,
      input.fontSizeHalfPoints,
      environment.fixedPointScale,
      environment.roundingMode
    );
    return { active, before, infos, positions, advanceOf, convert };
  }

  #failure(error: unknown): HarfBuzzShapingError {
    if (error instanceof HarfBuzzShapingError) return error;
    return new HarfBuzzShapingError('malformedFont', {
      diagnostic: error instanceof Error ? error.message : 'HarfBuzz shaping failed',
    });
  }

  /**
   * The sum of the advances of a run, without the run: line breaking asks for the width of every
   * word. Undefined when the face lacks a glyph, since another face can draw it.
   */
  advance(request: ShapeInput): number | undefined {
    const { input, environment } = this.#admit(request);
    const bytes = this.#shapableBytes(input, environment);
    try {
      const { infos, advanceOf, convert } = this.#glyphs(input, environment, bytes);
      let total = 0;
      for (let index = 0; index < infos.length; index += 1) {
        const glyph = infos[index]!;
        const { soundMark, xAdvance } = advanceOf(glyph, index);
        if ((soundMark?.glyph ?? glyph.codepoint) === 0) return undefined;
        total += convert(xAdvance);
      }
      return total;
    } catch (error) {
      throw this.#failure(error);
    }
  }

  /**
   * The advance of one character that stands for itself. HarfBuzz marks the glyphs whose shaping
   * looks at the text beside them. Two texts without such a mark shape together as they do apart.
   */
  ownAdvance(request: ShapeInput): number | undefined {
    const { input, environment } = this.#admit(request);
    let own = this.#own.get(environment);
    if (!own) this.#own.set(environment, (own = new Map()));
    let glyph = own.get(input.text);
    if (glyph === undefined) {
      const bytes = this.#shapableBytes(input, environment);
      try {
        const { active, infos, advanceOf } = this.#glyphs(
          input,
          environment,
          bytes,
          this.#harfBuzz.BufferFlag.PRODUCE_UNSAFE_TO_CONCAT
        );
        const [info] = infos;
        const isOwn =
          infos.length === 1 &&
          info!.codepoint !== 0 &&
          (info!.flags & (UNSAFE_TO_BREAK | UNSAFE_TO_CONCAT)) === 0 &&
          !hasSoundMark(input.text) &&
          !input.context;
        glyph = isOwn ? { units: advanceOf(info!, 0).xAdvance, perEm: active.unitsPerEm } : null;
      } catch (error) {
        throw this.#failure(error);
      }
      own.set(input.text, glyph);
    }
    if (!glyph) return undefined;
    return fontUnitsConverter(
      glyph.perEm,
      input.fontSizeHalfPoints,
      environment.fixedPointScale,
      environment.roundingMode
    )(glyph.units);
  }

  /**
   * The same sum for each part of a text, from one shaping call. HarfBuzz marks the glyphs before
   * which a text cannot be cut without shaping it anew. A part between two cuts that carry no
   * such mark shapes alone as it does here. For the others, and where the face lacks a glyph, the
   * answer is undefined.
   */
  advances(request: ShapeInput, ends: readonly number[]): readonly (number | undefined)[] {
    const { input, environment } = this.#admit(request);
    const bytes = this.#shapableBytes(input, environment);
    if (environment.direction !== 'ltr' || input.context) return ends.map(() => undefined);
    try {
      const { infos, advanceOf, convert } = this.#glyphs(input, environment, bytes);
      let index = 0;
      let opens = true;
      return ends.map((end) => {
        let total = 0;
        let isWhole = opens;
        for (; index < infos.length && infos[index]!.cluster < end; index += 1) {
          const { soundMark, xAdvance } = advanceOf(infos[index]!, index);
          if ((soundMark?.glyph ?? infos[index]!.codepoint) === 0) isWhole = false;
          total += convert(xAdvance);
        }
        const next = infos[index];
        opens = !next || (next.cluster === end && (next.flags & UNSAFE_TO_BREAK) === 0);
        return isWhole && opens ? total : undefined;
      });
    } catch (error) {
      throw this.#failure(error);
    }
  }

  shape(request: ShapeInput): ShapedRun {
    const { input, environment } = this.#admit(request);
    const { text } = input;
    const cacheKey = this.#keys.keyOf(input, environment);
    const cached = this.#shapeResults.get(cacheKey, true);
    if (cached) {
      this.#instrumentation?.onShapeCacheEvent?.(
        Object.freeze({ kind: 'hit', retainedBytes: this.#shapeResults.bytes })
      );
      return cached;
    }
    this.#instrumentation?.onShapeCacheEvent?.(
      Object.freeze({ kind: 'miss', retainedBytes: this.#shapeResults.bytes })
    );
    const bytes = this.#shapableBytes(input, environment);
    try {
      const { active, before, infos, positions, advanceOf, convert } = this.#glyphs(
        input,
        environment,
        bytes
      );
      const { face, font } = active;
      const exactAdvance = exactFontUnitsConverter(
        face.upem,
        input.fontSizeHalfPoints,
        environment.fixedPointScale
      );
      const exactAdvancesX: number[] = [];
      let originX = fixedPoint(0);
      let originY = fixedPoint(0);
      const runOutlines = new Map<number, GlyphOutline>();
      const glyphs: ShapedGlyph[] = infos.map((glyph, index) => {
        const position = positions[index];
        const { soundMark, xAdvance } = advanceOf(glyph, index);
        exactAdvancesX.push(exactAdvance(xAdvance));
        const advanceX = convert(xAdvance);
        const advanceY = convert(position?.yAdvance ?? 0);
        const glyphId = soundMark?.glyph ?? glyph.codepoint;
        const cluster = glyph.cluster - before.length;
        if (
          !Number.isSafeInteger(glyphId) ||
          glyphId < 0 ||
          !Number.isSafeInteger(cluster) ||
          cluster < 0
        )
          throw new RangeError('Invalid shaped glyph or cluster index');
        const positioned = {
          id: glyphId,
          cluster,
          originX,
          originY,
          advanceX,
          advanceY,
          offsetX: convert(position?.xOffset ?? 0),
          offsetY: convert(position?.yOffset ?? 0),
          outline:
            runOutlines.get(glyphId) ??
            (() => {
              const outline = this.#outline(active, glyphId);
              runOutlines.set(glyphId, outline);
              return outline;
            })(),
        };
        originX = fixedPoint(originX + advanceX);
        originY = fixedPoint(originY + advanceY);
        return Object.freeze(positioned);
      });
      const extents = font.hExtents();
      // Shape w:t (CT_Text, ECMA-376 Part 1 §17.3.3.31) in its resolved face.
      // This shaper owns every record. Freeze them once, without the defensive copies
      // createShapedRun makes for caller-owned runs. The environment and bidi level have
      // already passed validation. One primary span covers all glyphs by construction.
      const result: ShapedRun = Object.freeze({
        text,
        direction: environment.direction,
        bidiLevel: input.bidiLevel,
        glyphs: Object.freeze(glyphs),
        exactAdvancesX: Object.freeze(exactAdvancesX),
        clusters: clustersFromGlyphs(text, glyphs, environment.direction),
        fontSpans: Object.freeze(
          glyphs.length === 0
            ? []
            : [
                Object.freeze({
                  glyphStart: 0,
                  glyphEnd: glyphs.length,
                  font: environment.font,
                  fallbackIndex: null,
                }),
              ]
        ),
        metrics: Object.freeze({
          ascent: convert(extents.ascender),
          descent: convert(-extents.descender),
          lineGap: convert(extents.lineGap),
        }),
      });
      const resultBytes = shapedRunStorageBytes(result, runOutlines);
      if (resultBytes > this.#maxShapedRunBytes) {
        throw new HarfBuzzShapingError('shapedRunOverLimit', {
          limit: this.#maxShapedRunBytes,
          actual: resultBytes,
        });
      }
      const cachedBytes = shapeCacheEntryStorageBytes(cacheKey, resultBytes);
      if (cachedBytes > this.#maxCachedShapeBytes) {
        this.#instrumentation?.onShapeCacheEvent?.(
          Object.freeze({ kind: 'skipped', retainedBytes: this.#shapeResults.bytes })
        );
        return result;
      }
      while (
        this.#shapeResults.size >= this.#maxCachedShapes ||
        this.#shapeResults.bytes + cachedBytes > this.#maxCachedShapeBytes
      ) {
        const oldest = this.#shapeResults.oldest();
        if (!oldest) break;
        this.#shapeResults.delete(oldest.key);
        this.#instrumentation?.onShapeCacheEvent?.(
          Object.freeze({ kind: 'evicted', retainedBytes: this.#shapeResults.bytes })
        );
      }
      this.#shapeResults.set(cacheKey, result, cachedBytes);
      this.#instrumentation?.onShapeCacheEvent?.(
        Object.freeze({ kind: 'stored', retainedBytes: this.#shapeResults.bytes })
      );
      return result;
    } catch (error) {
      throw this.#failure(error);
    }
  }
}
