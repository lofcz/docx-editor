// A marker is measured once for a measurer, and again when a face that the page loaded later
// measures differently.

import { expect, test } from 'bun:test';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { listMarkerWidth } from '../list-marker-geometry.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import { refreshMeasuredFaces, withMeasuredFaceRefresh } from '../measured-face-refresh-port.ts';
import { resolveRunStyle } from '../run-style.ts';
import type { TextMeasurer } from '../semantic-records.ts';

test('a loaded face changes the width of a marker', () => {
  let scale = 1;
  let measured = 0;
  const plain = createFixedMeasurer();
  const measurer: TextMeasurer = withMeasuredFaceRefresh(
    {
      ...plain,
      measure: (text, style) => ((measured += 1), plain.measure(text, style) * scale),
    },
    () => true
  );
  const item = { markerText: '12.', markerStyle: resolveRunStyle([]) } as ResolvedListItem;
  const width = listMarkerWidth(item, measurer);
  expect(listMarkerWidth(item, measurer)).toBe(width);
  expect(measured).toBe(1);
  scale = 2;
  refreshMeasuredFaces(measurer);
  expect(listMarkerWidth(item, measurer)).toBeCloseTo(2 * width);
});
