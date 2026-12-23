// Phonetic guides (`w:ruby`, CT_Ruby, ECMA-376 Part 1, 17.3.3.25): small text above other text.
//
// The base is ordinary text of its line, and the guide belongs to it: both stay on one line, the
// wider of the two sets their width, and the line grows until the guide fits above its base. The
// guide is no text of the paragraph. It has no offsets, so no caret and no search goes into it.

import { displayText, type ResolvedRunStyle } from './run-style.ts';
import { extentWithRoomAbove } from './run-text-effect-extent.ts';
import type { runProjection } from './field-display-input.ts';
import type { FieldAwarePiece } from './field-pieces.ts';
import { piecesOfParagraphForDisplay } from './field-projection-display.ts';
import { cutPiece, fittablePiece, inFitTextGroup } from './fit-text-groups.ts';
import { styleForFontSlot, type FontSlot } from './script-itemization.ts';
import { sizeScriptRuns } from './script-sizing.ts';
import type { TextMeasurer } from './text-measurer.ts';
import { RUBY, paragraphContentFlags } from '../store/package/paragraph-content-flags.ts';
import { isRubyRun, WML_NAMESPACE_URI } from '../store/package/ooxml-shared.ts';
import type { OoxmlElement, OoxmlNode } from '../store/package/ooxml-tree.ts';
import { paragraphOffsetIndex } from '../store/store/tree-op-segments.ts';
import type { OoxmlProperty } from '../store/store/tree-op-types.ts';

/** A part of a guide in one style. */
export interface GuidePart {
  readonly text: string;
  readonly props: readonly OoxmlProperty[];
  readonly style: ResolvedRunStyle;
  readonly fontSlot?: FontSlot;
  /** From the left edge of the base text. */
  readonly x: number;
  readonly width: number;
  readonly height: number;
  readonly ascent: number;
}

export interface TextGuide {
  /** Its baseline above that of the base (`w:hpsRaise`, 17.3.3.13). */
  readonly risePt: number;
  readonly parts: readonly GuidePart[];
}

/** What the text that starts at `start` takes from its guide. */
export interface GuidedText {
  readonly start: number;
  readonly guide: TextGuide;
  /** Room before the base text. */
  readonly leadPt: number;
}

const child = (node: OoxmlNode | undefined, localName: string): OoxmlElement | undefined => {
  if (!node || node.kind === 'textValue') return undefined;
  const children: readonly OoxmlNode[] = node.children;
  return children.find(
    (item): item is OoxmlElement =>
      item.kind !== 'textValue' &&
      item.namespaceUri === WML_NAMESPACE_URI &&
      item.localName === localName
  );
};
const valueOf = (node: OoxmlElement | undefined): string | undefined =>
  node?.attributes.find(({ localName }) => localName === 'val')?.value;

/** Half points, or null. More than 1638 pt is no size of text (ST_HpsMeasure, 22.9.2.7). */
function halfPoints(node: OoxmlElement | undefined): number | null {
  const value = valueOf(node);
  if (value === undefined || !/^\d{1,4}$/.test(value)) return null;
  return Math.min(Number(value), 3276) / 2;
}

/** The runs with a guide in a paragraph, in order. */
function* rubyRunsIn(node: OoxmlElement): Generator<OoxmlElement> {
  for (const inner of node.children as readonly OoxmlNode[]) {
    if (inner.kind === 'textValue' || inner.kind === 'run') continue;
    if (isRubyRun(inner)) yield inner;
    else yield* rubyRunsIn(inner);
  }
}

interface Spread {
  readonly lead: number;
  /** After each character but the last. */
  readonly gap: number;
  readonly trail: number;
}

/** Where the narrower of base and guide stands in `slack` (`w:rubyAlign`, ST_RubyAlign, 17.18.77). */
function spreadOf(align: string | undefined, slack: number, characters: number): Spread {
  if (!(slack > 0)) return { lead: 0, gap: 0, trail: 0 };
  if (align === 'left') return { lead: 0, gap: 0, trail: slack };
  if (align === 'right' || align === 'rightVertical') return { lead: slack, gap: 0, trail: 0 };
  if (align === 'distributeLetter' && characters > 1)
    return { lead: 0, gap: slack / (characters - 1), trail: 0 };
  if (align === 'distributeSpace') {
    const gap = slack / characters;
    return { lead: gap / 2, gap, trail: gap / 2 };
  }
  return { lead: slack / 2, gap: 0, trail: slack / 2 };
}

const countOf = (pieces: readonly FieldAwarePiece[]): number =>
  pieces.reduce((sum, { text }) => sum + [...text].length, 0);

const spaced = (piece: FieldAwarePiece, extraPt: number): FieldAwarePiece =>
  extraPt === 0
    ? piece
    : {
        ...piece,
        style: {
          ...piece.style,
          characterSpacingPt: piece.style.characterSpacingPt + extraPt,
        },
      };

const faceOf = (piece: FieldAwarePiece): ResolvedRunStyle =>
  styleForFontSlot(piece.style, piece.fontSlot);
const widthOf = (piece: FieldAwarePiece, measurer: TextMeasurer): number => {
  const face = faceOf(piece);
  return measurer.measure(displayText(piece.text, face), face);
};
const metricsOf = (piece: FieldAwarePiece, measurer: TextMeasurer) => {
  const face = faceOf(piece);
  return measurer.lineMetrics(face, displayText(piece.text, face));
};
const totalWidth = (pieces: readonly FieldAwarePiece[], measurer: TextMeasurer): number =>
  pieces.reduce((sum, piece) => sum + widthOf(piece, measurer), 0);

/** The last character stands alone where its room after it differs from the others. */
function spreadBase(
  base: readonly FieldAwarePiece[],
  { gap, trail }: Spread
): readonly FieldAwarePiece[] {
  if (gap === trail) return base.map((piece) => spaced(piece, gap));
  const last = base[base.length - 1]!;
  const cut = last.text.length - [...last.text].at(-1)!.length;
  const canCut = !last.projected && last.end - last.start === last.text.length;
  const ends = canCut && cut > 0 ? cutPiece(last, cut) : [last];
  return [
    ...[...base.slice(0, -1), ...ends.slice(0, -1)].map((piece) => spaced(piece, gap)),
    spaced(ends[ends.length - 1]!, trail),
  ];
}

/** The guide over `base`, and the base in the width of both. A base wider than `line` wraps. */
function guided(
  base: readonly FieldAwarePiece[],
  ruby: OoxmlElement,
  guidePieces: readonly FieldAwarePiece[],
  measurer: TextMeasurer,
  line: number
): readonly FieldAwarePiece[] {
  const properties = child(ruby, 'rubyPr');
  const [own, above] = [totalWidth(base, measurer), totalWidth(guidePieces, measurer)];
  const align = own > line ? 'left' : valueOf(child(properties, 'rubyAlign'));
  const room = spreadOf(align, above - own, countOf(base));
  const over = spreadOf(align, own - above, countOf(guidePieces));
  const ascents = base.map((piece) => metricsOf(piece, measurer).baseline);
  const risePt = halfPoints(child(properties, 'hpsRaise')) ?? Math.max(...ascents);
  let x = over.lead - room.lead;
  let top = 0;
  const parts = guidePieces.map((plain): GuidePart => {
    const piece = spaced(plain, over.gap);
    const width = widthOf(piece, measurer);
    const { height, baseline: ascent } = metricsOf(piece, measurer);
    const { text, props, style, fontSlot } = piece;
    top = Math.max(top, risePt + ascent);
    const part = { text, props, style, ...(fontSlot ? { fontSlot } : {}) };
    x += width;
    return { ...part, x: x - width, width, height, ascent };
  });
  const guide: TextGuide = { risePt, parts };
  const { start } = base[0]!;
  const guidedText: GuidedText = { start, guide, leadPt: room.lead };
  return spreadBase(
    base.map((piece, at) => {
      const textEffectExtent = extentWithRoomAbove(piece.style, top - ascents[at]!);
      return textEffectExtent ? { ...piece, style: { ...piece.style, textEffectExtent } } : piece;
    }),
    room
  ).map((piece) => ({ ...inFitTextGroup(piece, start), guided: guidedText }));
}

/**
 * The pieces of a paragraph with its guides over their base text. `projection` is that of the
 * paragraph: the runs of a guide read like its own.
 */
export function withTextGuides(
  pieces: FieldAwarePiece[],
  paragraph: OoxmlNode,
  measurer: TextMeasurer,
  projection: ReturnType<typeof runProjection>,
  line: number
): FieldAwarePiece[] {
  if (paragraph.kind !== 'paragraph' || !(paragraphContentFlags(paragraph) & RUBY)) return pieces;
  const project = ({ children }: OoxmlElement): readonly FieldAwarePiece[] => {
    const own = { ...paragraph, children } as OoxmlNode;
    const input = { ...projection, paragraph: own, tocLinkStyleRanges: undefined };
    return sizeScriptRuns(piecesOfParagraphForDisplay(input), measurer).filter(fittablePiece);
  };
  const offsets = paragraphOffsetIndex(paragraph);
  let out = pieces;
  for (const run of rubyRunsIn(paragraph)) {
    const range = offsets.spanOf(run);
    const ruby = child(run, 'ruby');
    const guide = child(ruby, 'rt');
    if (!range || range.end === range.start || !ruby || !guide) continue;
    const { start, end } = range;
    const cut = out.flatMap((piece) => {
      if (piece.projected || piece.end - piece.start !== piece.text.length) return [piece];
      const at = [start, end].filter((edge) => edge > piece.start && edge < piece.end);
      let rest = piece;
      const parts: FieldAwarePiece[] = [];
      for (const edge of at) {
        const [before, after] = cutPiece(rest, edge - rest.start);
        parts.push(before);
        rest = after;
      }
      return [...parts, rest];
    });
    const from = cut.findIndex((piece) => piece.start >= start && piece.end > piece.start);
    let to = from;
    while (to >= 0 && to < cut.length && cut[to]!.end <= end) to += 1;
    const base = from < 0 ? [] : cut.slice(from, to);
    const text = project(guide);
    // A picture or a break under a guide keeps its own place, and the guide has none there.
    if (base.length === 0 || text.length === 0 || !base.every(fittablePiece)) continue;
    out = [...cut.slice(0, from), ...guided(base, ruby, text, measurer, line), ...cut.slice(to)];
  }
  return out;
}

/** What the text of `piece` from `start` on takes from a guide: only its first text has one. */
export function guidedAt(
  { guided: own }: { readonly guided?: GuidedText },
  start: number
): GuidedText | undefined {
  return own?.start === start ? own : undefined;
}

/** `gap` before a word, with the room that a wide guide takes before its text. */
export function withGuideLead(
  gap: (text?: string, start?: number) => number,
  piece: { readonly guided?: GuidedText },
  candidateStart: number
): (text?: string, start?: number) => number {
  if (!piece.guided?.leadPt) return gap;
  return (text, start = candidateStart) => gap(text, start) + (guidedAt(piece, start)?.leadPt ?? 0);
}
