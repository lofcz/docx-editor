import { englishFamily, sameFontFamily } from '../store/package/default-font-faces.ts';
import type { FontSubstitution } from './font-resource.ts';
import { layoutRunHalfPointsOf } from './layout-run-shape.ts';
import { glyphSizeFactorOf, type ResolvedRunStyle } from './run-style.ts';

// The single-spaced line box of an authored family that hosts rarely have.
//
// With no face of its own, a run measures its line on whatever face the fallback picks, and
// that face's ascent and descent move every line and every page break. The authored face's
// box is a property of the family, so it is recorded here and kept whatever face draws the
// glyphs, the way a packaged plan's `lineMetrics` keeps it for its substitute. Widths are not
// recorded: they need the face, and a face that is not metric-compatible would trade one
// error for another. Values are ascent, descent and leading in 2048ths of an em.
// The same box applies to all four faces of each family.
const LINE_BOXES = new Map(
  [
    // Equations stand on the box of Cambria. The font's own box makes room for its tallest
    // grown delimiters, several ems, which no line of an equation takes.
    Object.freeze({ ...recordedFamily('Cambria Math', 1946, 455), everyFace: true }),
    recordedFamily('Garamond', 1765, 539),
    // ECMA-376 Part 1 §17.8.2 permits preserving the physical metrics of w:rFonts
    // (CT_Fonts, §17.3.2.26). For automatic w:spacing (CT_Spacing, §17.3.1.33),
    // this face has a one-em glyph band plus one fifth of an em above it.
    recordedFamily('Helvetica', 1577, 471, 2048 / 5),
    recordedFamily('Segoe UI', 2210, 514),
    // Read from the Windows font files: `usWinAscent` and `usWinDescent`.
    recordedFamily('Consolas', 1884, 514),
    recordedFamily('Palatino Linotype', 2150, 613),
    recordedFamily('Verdana', 2059, 430),
    recordedFamily('Tahoma', 2049, 423),
    recordedFamily('Georgia', 1878, 449),
    recordedFamily('Comic Sans MS', 2257, 597),
    recordedFamily('Arial Black', 2254, 634),
    recordedFamily('Trebuchet MS', 1923, 455),
    recordedFamily('Lucida Console', 1616, 432),
    recordedFamily('Lucida Sans Unicode', 2246, 901),
    recordedFamily('Arial Unicode MS', 2189, 555),
    // East Asian families of one em. Each line takes 15% of an em on both sides, as
    // `cjk-line-metrics.ts` gives it to their own faces; a stand-in is often half an em taller.
    ...['MS Mincho', 'MS PMincho', 'MS Gothic', 'MS PGothic', 'MS UI Gothic'].map(oneEmFamily),
    ...['SimSun', 'NSimSun', 'SimHei', 'KaiTi', 'FangSong'].map(oneEmFamily),
  ].map((record): readonly [string, RecordedFamily] => [record.family.toLowerCase(), record])
);

/** A line box as em ratios, the shape of a font substitution's `lineMetrics`. */
export interface LineBoxEm {
  readonly heightEm: number;
  readonly baselineEm: number;
}

interface RecordedFamily {
  readonly family: string;
  readonly glyphs: LineBoxEm;
  readonly em: LineBoxEm;
  /** The box applies to the family's own face as well. */
  readonly everyFace?: true;
}

function lineBoxEm(ascent: number, descent: number, gap: number): LineBoxEm {
  return Object.freeze({
    heightEm: (ascent + descent + gap) / 2048,
    baselineEm: (ascent + gap) / 2048,
  });
}

function recordedFamily(family: string, ascent: number, descent: number, gap = 0): RecordedFamily {
  const glyphs = lineBoxEm(ascent, descent, 0);
  return Object.freeze({ family, glyphs, em: gap ? lineBoxEm(ascent, descent, gap) : glyphs });
}

/** 220 and 36 of 256 units, and 38 more on each side. The glyphs keep the em. */
function oneEmFamily(family: string): RecordedFamily {
  return Object.freeze({ family, glyphs: lineBoxEm(1760, 288, 0), em: lineBoxEm(2064, 592, 0) });
}

/** The authored metrics for a recorded family name, localized (`ＭＳ 明朝`) or English. */
export function recordedLineBoxFamily(family: string | null | undefined) {
  return family ? LINE_BOXES.get(englishFamily(family).toLowerCase()) : undefined;
}

/** A synthesized weight or style still uses the supplied family's own metrics. */
function recordedSubstitute(requested: string, resolved: string) {
  const recorded = recordedLineBoxFamily(requested);
  return recorded && !sameFontFamily(requested, resolved) ? recorded : undefined;
}

/** The box that the family's own face takes in the place of the one in its font file. */
export function ownFaceLineBox(family: string): LineBoxEm | undefined {
  const recorded = recordedLineBoxFamily(family);
  return recorded?.everyFace ? recorded.em : undefined;
}

export function substituteLineBox(requested: string, resolved: string): LineBoxEm | undefined {
  return recordedSubstitute(requested, resolved)?.em;
}

/**
 * ECMA-376 Part 1 §17.8.2 permits matching the physical characteristics of w:rFonts
 * (CT_Fonts, §17.3.2.26). Select w:t (CT_Text, §17.3.3.31) from ascent to descent.
 * Extra leading affects paragraph layout only. Explicit metrics take precedence.
 * @internal
 */
export function substituteGlyphBox(
  substitution: FontSubstitution | null
): FontSubstitution['lineMetrics'] {
  if (!substitution) return undefined;
  return (
    substitution.lineMetrics ??
    recordedSubstitute(substitution.requested.family, substitution.resolved.family)?.glyphs
  );
}

/**
 * The authored family's line box at the run's size, or undefined when the family is not
 * recorded. Only for a run whose family resolved to no face: a face the host supplied for
 * the family carries its own box.
 */
export function authoredLineBox(
  style: ResolvedRunStyle
): { readonly height: number; readonly baseline: number } | undefined {
  const recorded = recordedLineBoxFamily(style.fontFamily);
  if (!recorded) return undefined;
  const sizePt = (layoutRunHalfPointsOf(style) / 2) * glyphSizeFactorOf(style);
  return { height: recorded.em.heightEm * sizePt, baseline: recorded.em.baselineEm * sizePt };
}
