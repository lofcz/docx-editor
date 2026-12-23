// Text art as shapes, with real glyph outlines: all of the text, in the room of its shape.

import { beforeAll, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import {
  FontResolutionError,
  HARFBUZZ_SHAPING_LIBRARY,
  createFixedMeasurer,
  createFontResourceSnapshot,
  createHarfBuzzTextShaper,
  createShapedMeasurer,
  harfBuzzFontValidator,
  initializeHarfBuzz,
  sha256FontBytes,
  type FontRequest,
  type TextMeasurer,
} from '../index.ts';
import { layoutTextArt } from '../drawing-text-art.ts';
import type { LegacyTextArtProjection } from '../../store/package/legacy-vml-text-art.ts';
import { legacyTextArtGuides, textWarpGuides } from '../../store/package/text-art-guides.ts';

const [WIDTH, HEIGHT] = [300, 120];
let measurer: TextMeasurer;

beforeAll(async () => {
  await initializeHarfBuzz();
  const request: FontRequest = { family: 'DejaVu Sans', weight: 400, style: 'normal' };
  const bytes = new Uint8Array(
    readFileSync(new URL('./fixtures/fonts/DejaVuSans.ttf', import.meta.url))
  );
  const resolved = createFontResourceSnapshot({
    epoch: 1,
    maxFontBytes: 2_000_000,
    resources: [{ request, id: 'dejavu', bytes, hash: sha256FontBytes(bytes), faceIndex: 0 }],
    validateFont: harfBuzzFontValidator,
  }).resolve(request);
  if (resolved instanceof FontResolutionError) throw resolved;
  measurer = createShapedMeasurer({
    shaper: createHarfBuzzTextShaper(),
    resolveFont: () => resolved,
    fallback: createFixedMeasurer(6, 14),
    shapingLibrary: HARFBUZZ_SHAPING_LIBRARY,
    unicodeDataVersion: '15.1',
  });
});

const art = (own: Partial<LegacyTextArtProjection>): LegacyTextArtProjection => ({
  text: 'HIIIH',
  fontFamily: 'DejaVu Sans',
  bold: false,
  italic: false,
  fillHex: '000000',
  fillAlpha: 1,
  strokeHex: null,
  strokeAlpha: 1,
  strokeWidthPt: 0,
  rotationDegrees: 0,
  trim: true,
  ...own,
});

/** The box of each glyph in points, in the order of the text. */
function glyphs(own: Partial<LegacyTextArtProjection>) {
  const { components } = layoutTextArt(art(own), WIDTH, HEIGHT, measurer);
  expect(components).toHaveLength(1);
  return components![0]!.subpathsEmu.map((points) => {
    const [xs, ys] = [points.map(({ x }) => x / 12_700), points.map(({ y }) => y / 12_700)];
    return {
      left: Math.min(...xs),
      right: Math.max(...xs),
      top: Math.min(...ys),
      bottom: Math.max(...ys),
    };
  });
}
const vml = (number: number, ...adjust: number[]) => ({
  guides: legacyTextArtGuides(number, adjust)!,
});

test('plain text fills its box', () => {
  const boxes = glyphs(vml(136));
  expect(boxes).toHaveLength(5);
  expect(boxes[0]!.left).toBeCloseTo(0, 1);
  expect(boxes[4]!.right).toBeCloseTo(WIDTH, 1);
  for (const { top, bottom } of boxes) {
    expect(top).toBeCloseTo(0, 1);
    expect(bottom).toBeCloseTo(HEIGHT, 1);
  }
});

test('every shape shows every glyph in its room', () => {
  for (let number = 136; number <= 175; number += 1)
    for (const text of ['HIIIH', 'HI\nIIH']) {
      const boxes = glyphs({ text, ...vml(number), align: 'stretch', fontSizePt: 24 });
      expect(boxes).toHaveLength(5);
      // Text that stands on a line reaches over the box by its height.
      const reach = number >= 144 && number <= 147 ? 60 : 1;
      for (const { left, right, top, bottom } of boxes) {
        expect(right - left).toBeGreaterThan(0.5);
        expect(bottom - top).toBeGreaterThan(0.5);
        expect(left).toBeGreaterThan(-reach);
        expect(top).toBeGreaterThan(-reach);
        expect(right).toBeLessThan(WIDTH + reach);
        expect(bottom).toBeLessThan(HEIGHT + reach);
      }
    }
});

test('a triangle is highest in its middle, and a can bends as one', () => {
  const [first, , middle, , last] = glyphs(vml(138, 10_800)).map(({ top, bottom }) => bottom - top);
  expect(middle!).toBeGreaterThan(first! + 20);
  expect(first!).toBeCloseTo(last!, 0);
  const can = glyphs(vml(175, 7_200));
  expect(can[2]!.top).toBeCloseTo(HEIGHT / 3, 0);
  expect(can[2]!.bottom).toBeCloseTo(HEIGHT, 0);
  expect(can[2]!.bottom - can[2]!.top).toBeLessThan(HEIGHT * 0.7);
  expect(can[0]!.top).toBeLessThan(10);
});

test('lines stand below each other, and a short one in the middle or at a side', () => {
  const at = (align?: 'left' | 'right' | 'stretch') => {
    const boxes = glyphs({ text: 'HIIIH\n\nII', ...vml(136), ...(align ? { align } : {}) });
    const [long, short] = [boxes.slice(0, 5), boxes.slice(5)];
    expect(Math.max(...long.map(({ bottom }) => bottom))).toBeLessThan(short[0]!.top);
    return [short[0]!.left, short[1]!.right] as const;
  };
  const [left, right] = at();
  expect(left).toBeCloseTo(WIDTH - right, 1);
  expect(left).toBeGreaterThan(50);
  expect(at('left')[0]).toBeCloseTo(0, 1);
  expect(at('right')[1]).toBeCloseTo(WIDTH, 1);
  expect(at('stretch')).toEqual([expect.closeTo(0, 1), expect.closeTo(WIDTH, 1)]);
});

test('text on an arch has its size and stands upright on it', () => {
  const guides = textWarpGuides('textArchUp', [])!;
  const [first, , middle, , last] = glyphs({ guides, fontSizePt: 24 });
  expect(middle!.bottom).toBeCloseTo(0, 0);
  expect(middle!.bottom - middle!.top).toBeCloseTo(24 * 0.73, 0);
  expect(first!.bottom).toBeGreaterThan(middle!.bottom);
  expect(first!.left + last!.right).toBeCloseTo(WIDTH, 0);
});

test('the shadow and a flip count, and the ink says how far it reaches', () => {
  const shadow = { dxEmu: 127_000, dyEmu: -63_500, blurEmu: 0, hex: '808080', alpha: 1 };
  const laid = layoutTextArt(art({ ...vml(136), shadow }), WIDTH, HEIGHT, measurer);
  expect(laid.components![0]!.shadow).toEqual(shadow);
  const { left, top, right, bottom } = laid.inkBounds!;
  for (const [reached, wanted] of [
    [left, 0],
    [top, -5],
    [right, WIDTH + 10],
    [bottom, HEIGHT],
  ] as const)
    expect(reached).toBeCloseTo(wanted, 1);
  const plain = glyphs({ text: 'HI', ...vml(136) });
  const flipped = glyphs({ text: 'HI', ...vml(136), flip: { x: true, y: false } });
  expect(flipped[0]!.left).toBeCloseTo(WIDTH - plain[0]!.right, 1);
});

test('a further line on an arch stands inside the first, with whole letters', () => {
  const guides = textWarpGuides('textArchUp', [])!;
  const text = 'HIIIH\nHIIIH';
  const boxes = glyphs({ text, guides, fontSizePt: 24, align: 'stretch' });
  const [outer, inner] = [boxes.slice(0, 5), boxes.slice(5)];
  expect(inner[2]!.top).toBeGreaterThan(outer[2]!.bottom);
  expect(inner[2]!.bottom - inner[2]!.top).toBeCloseTo(outer[2]!.bottom - outer[2]!.top, 0);
  // The letters stand side by side on the shorter line too.
  for (const line of [outer, inner])
    for (const [at, { left }] of line.entries())
      if (at > 0) expect(left).toBeGreaterThan(line[at - 1]!.left);
  expect(inner[0]!.left).toBeGreaterThan(outer[0]!.left + 5);
});
