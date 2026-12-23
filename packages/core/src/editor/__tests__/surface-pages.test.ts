import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import {
  applyPageOffsets,
  canScrollWithoutMeasuringPages,
  retainAdjacentPages,
  surfaceExtent,
} from '../surface-pages.ts';
import { pagesToMaterialize } from '@docx-editor.dev/core/layout';
import { paintSemanticLayout } from '../../output/semantic-paint.ts';
import type { SemanticLayout } from '@docx-editor.dev/core/layout';

function syntheticLayout(
  pages: ReadonlyArray<{
    readonly index: number;
    readonly width: number;
    readonly height?: number;
    readonly margin?: number;
    readonly table?: { x: number; width: number };
  }>
): SemanticLayout {
  return {
    revision: 0,
    pages: pages.map((page) => ({
      index: page.index,
      box: {
        x: 0,
        y: page.index * 124,
        width: page.width,
        height: page.height ?? 100,
      },
      contentBox: { x: page.margin ?? 0, y: page.index * 124, width: page.width, height: 100 },
      fragments: page.table ? [{ kind: 'table', box: { ...page.table, y: 0, height: 20 } }] : [],
    })),
  } as unknown as SemanticLayout;
}

test('skips viewport reads only when scrolling can retain every sheet and its horizontal extent', () => {
  for (const length of [1, 2, 3, 4, 5, 20]) {
    const layout = syntheticLayout(Array.from({ length }, (_, index) => ({ index, width: 600 })));
    const built = new Set(layout.pages.map((page) => page.index));
    const alwaysRetained = layout.pages.every((page) => {
      const viewport = { top: page.box.y + 5, height: 1 };
      const visible = pagesToMaterialize({ layout, viewport, overscanPages: 0 });
      return retainAdjacentPages(layout, visible, built)?.size === length;
    });
    expect(canScrollWithoutMeasuringPages(layout, built)).toBe(alwaysRetained);
    built.delete(0);
    expect(canScrollWithoutMeasuringPages(layout, built)).toBe(false);
  }
  const first = { index: 0, width: 600 };
  for (const second of [
    { index: 1, width: 604 },
    { index: 1, width: 600, table: { x: -10, width: 650 } },
  ]) {
    expect(canScrollWithoutMeasuringPages(syntheticLayout([first, second]), new Set([0, 1]))).toBe(
      false
    );
  }
});

describe('surfaceExtent width aggregation', () => {
  test('empty layout yields zero width and height', () => {
    const extent = surfaceExtent(syntheticLayout([]), undefined);
    expect(extent.width).toBe(0);
    expect(extent.height).toBe(0);
    expect(extent.pageOffsetX.size).toBe(0);
  });

  test('empty materialized set yields zero width', () => {
    const layout = syntheticLayout([{ index: 0, width: 612 }]);
    expect(surfaceExtent(layout, new Set()).width).toBe(0);
  });

  test('uses the width of the widest materialized page', () => {
    const layout = syntheticLayout([
      { index: 0, width: 612 },
      { index: 1, width: 792 },
      { index: 2, width: 500 },
    ]);
    expect(surfaceExtent(layout, undefined).width).toBe(792);
    expect(surfaceExtent(layout, new Set([0, 2])).width).toBe(612);
    expect(surfaceExtent(layout, new Set([1])).width).toBe(792);
  });

  test('centres narrower pages when materialized widths differ', () => {
    const layout = syntheticLayout([
      { index: 0, width: 612 },
      { index: 1, width: 792 },
    ]);
    const extent = surfaceExtent(layout, new Set([0, 1]));
    expect(extent.width).toBe(792);
    expect(extent.pageOffsetX.get(0)).toBe(90);
    expect(extent.pageOffsetX.get(1)).toBe(0);
  });

  test('includes columns beyond the right paper edge only when that sheet is built', () => {
    const layout = syntheticLayout([
      { index: 0, width: 600, margin: 36, table: { x: 12, width: 700 } },
      { index: 1, width: 600 },
    ]);
    expect(surfaceExtent(layout, new Set([0])).width).toBe(748);
    expect(surfaceExtent(layout, new Set([1])).width).toBe(600);
    expect(layout.pages[0]!.box.width).toBe(600);
  });

  test('keeps both edges reachable for a wide centred table and offsets all sheets together', () => {
    const layout = syntheticLayout([
      { index: 0, width: 600, margin: 36, table: { x: -136, width: 800 } },
      { index: 1, width: 700 },
    ]);
    const extent = surfaceExtent(layout, undefined);
    expect(extent.width).toBe(800);
    expect(extent.pageOffsetX.get(0)).toBe(100);
    expect(extent.pageOffsetX.get(1)).toBe(50);
  });

  test('handles more pages than the spread argument limit without throwing', () => {
    // V8 caps call arguments around 65k; a hostile-but-valid document can exceed that.
    const pageCount = 70_000;
    const widestIndex = 42_000;
    const widestRight = 900;
    const layout = syntheticLayout(
      Array.from({ length: pageCount }, (_, index) => ({
        index,
        width: index === widestIndex ? widestRight : 612,
      }))
    );
    expect(() => surfaceExtent(layout, undefined)).not.toThrow();
    expect(surfaceExtent(layout, undefined).width).toBe(widestRight);
    expect(surfaceExtent(layout, new Set([widestIndex])).width).toBe(widestRight);
  });
});

test('centering follows the drawn sheets across zoom, materialization and width changes', () => {
  const layer = document.createElement('div');
  const layout = syntheticLayout([
    { index: 0, width: 300 },
    { index: 1, width: 400 },
  ]);
  function draw(scale: number, materialize: Set<number>) {
    paintSemanticLayout(layer, layout, { scale, materialize });
    applyPageOffsets(layer, surfaceExtent(layout, materialize), scale);
    return [...layer.children].map((sheet) => (sheet as HTMLElement).style.left);
  }
  const mixed = new Set([0, 1]);
  expect(draw(1, mixed)).toEqual(['50px', '0px']);
  expect(draw(1, mixed)).toEqual(['50px', '0px']);
  expect(draw(1.5, mixed)).toEqual(['75px', '0px']);
  expect(draw(1.5, new Set([0]))).toEqual(['0px', '0px']);
  expect(draw(1.5, mixed)).toEqual(['75px', '0px']);
  expect(draw(1.5, new Set([1]))).toEqual(['0px', '0px']);
  expect(draw(1.5, mixed)).toEqual(['75px', '0px']);
});
