// The text of a DrawingML text box bent into a shape (`a:prstTxWarp`, ECMA-376 Part 1, 21.1.2.1.7).
//
// The story lays out flat, where it is read and edited. Its glyphs then stand between or on the lines
// of the shape, over the text area of the box. Paint shows them in place of the flat text, except in
// the box that is being edited.

import { freezeVectorShapeComponent } from '../store/package/drawing-vector-freeze.ts';
import type { VectorShapeComponent } from '../store/package/drawing-shape-projection.ts';
import type { TextArtGuide } from '../store/package/text-art-guides.ts';
import { styleForFontSlot } from './script-itemization.ts';
import { textArtOutline } from './text-art-outline.ts';
import {
  bendLines,
  guidesInBox,
  isInked,
  LONGEST_STEP,
  ringsOf,
  type ArtLine,
  type Rings,
} from './text-art-shape.ts';
import type { BlockFragmentRecord, LineRecord, TextMeasurer } from './semantic-records.ts';

const EMU_PER_POINT = 12_700;

/** The bent glyphs, in EMU from the corner of the drawing. They turn as the text does. */
export type TextboxWarp = readonly VectorShapeComponent[];

interface Look {
  readonly fillHex: string | null;
  readonly strokeHex: string | null;
  readonly strokeWidthPt: number;
}

const linesIn = (blocks: readonly BlockFragmentRecord[]): readonly LineRecord[] =>
  blocks.flatMap((block) => (block.kind === 'table' ? [] : block.lines));

/** The glyphs of a line, and how each of its spans looks. */
function glyphsOf(
  { spans, box, baseline }: LineRecord,
  automaticHex: string,
  longest: number,
  measurer: TextMeasurer
): ArtLine & { readonly looks: readonly Look[] } {
  const parts: Rings[] = [];
  const looks: Look[] = [];
  const inks: NonNullable<ArtLine['ink']>[] = [];
  for (const { text, style: own, fontSlot, box: place } of spans) {
    const style = styleForFontSlot(own, fontSlot);
    const outline = text.trim()
      ? (textArtOutline(text, style, measurer) ??
        textArtOutline(text, { ...style, fontFamily: null }, measurer))
      : undefined;
    if (!outline?.path) continue;
    const { left, top, right, bottom } = outline.ink;
    parts.push(
      ringsOf(outline.path, longest).map((ring) => ring.map(([x, y]) => [place.x + x, y] as const))
    );
    looks.push({
      fillHex: style.color ?? automaticHex,
      strokeHex: style.textOutline?.color ?? null,
      strokeWidthPt: style.textOutline?.widthPt ?? 0,
    });
    inks.push({ left: place.x + left, top, right: place.x + right, bottom });
  }
  const ink =
    inks.length === 0
      ? null
      : {
          left: Math.min(...inks.map(({ left }) => left)),
          top: Math.min(...inks.map(({ top }) => top)),
          right: Math.max(...inks.map(({ right }) => right)),
          bottom: Math.max(...inks.map(({ bottom }) => bottom)),
        };
  return { parts, looks, ink, baseline: box.y + baseline };
}

/**
 * Bends the lines of `blocks` into `area`, the text area of the box in points. `width` is the
 * measure that the lines were laid out in. Null when nothing can be bent: a face without outlines, or
 * a box without text.
 */
export function warpTextbox(
  blocks: readonly BlockFragmentRecord[],
  guides: readonly TextArtGuide[],
  area: Readonly<{ x: number; y: number; width: number; height: number }>,
  width: number,
  automaticHex: string,
  measurer: TextMeasurer
): TextboxWarp | null {
  if (!measurer.textOutline || !(area.width > 0 && area.height > 0)) return null;
  const lines = linesIn(blocks).map((line) =>
    glyphsOf(line, automaticHex, width * LONGEST_STEP, measurer)
  );
  while (lines.length > 0 && !isInked(lines[lines.length - 1]!)) lines.pop();
  const inked = lines.filter(isInked);
  if (inked.length === 0) return null;
  const components = bendLines(lines, guidesInBox(guides, area), { room: width }).flatMap(
    (parts, at) =>
      parts.map((rings, part) => {
        const { fillHex, strokeHex, strokeWidthPt } = inked[at]!.looks[part]!;
        return freezeVectorShapeComponent({
          subpathsEmu: rings.map((ring) =>
            ring.map(([x, y]) => ({
              x: Math.round(x * EMU_PER_POINT),
              y: Math.round(y * EMU_PER_POINT),
            }))
          ),
          subpathsClosed: rings.map(() => true),
          fillRule: 'nonzero',
          fillHex,
          fillAlpha: 1,
          strokeHex,
          strokeAlpha: 1,
          strokeWidthEmu: Math.round(strokeWidthPt * EMU_PER_POINT),
          strokeJoin: 'round',
        });
      })
  );
  return Object.freeze(components);
}
