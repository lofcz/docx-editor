// A story registers what its markers are measured with. A marker is measured when a key asks for
// it, so a pass over the first pages of a long document does not measure the markers of all.

import { expect, test } from 'bun:test';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import {
  listItemToken,
  listLayoutToken,
  registerListGeometry,
  rememberListItemShape,
} from '../list-marker-reuse.ts';
import type { ResolvedListItem } from '../list-resolve.ts';
import { refreshMeasuredFaces, withMeasuredFaceRefresh } from '../measured-face-refresh-port.ts';
import { resolveRunStyle } from '../run-style.ts';
import type { TextMeasurer } from '../semantic-records.ts';

function story(size: number): ReadonlyMap<string, ResolvedListItem> {
  const items = new Map<string, ResolvedListItem>();
  for (let at = 10; at < 10 + size; at += 1) {
    const item = {
      markerText: `${at}.`,
      markerStyle: resolveRunStyle([]),
      cacheToken: `text:${at}`,
    } as ResolvedListItem;
    rememberListItemShape(item, 'shape');
    items.set(`p${at}`, item);
  }
  return items;
}

function counting(scale = () => 1) {
  const plain = createFixedMeasurer();
  const seen = { measured: 0 };
  const measurer: TextMeasurer = withMeasuredFaceRefresh(
    {
      ...plain,
      measure: (text, style) => ((seen.measured += 1), plain.measure(text, style) * scale()),
    },
    () => true
  );
  return { measurer, seen };
}

test('a registered story measures the markers that are asked for', () => {
  const items = story(80);
  const { measurer, seen } = counting();
  registerListGeometry(items, measurer);
  expect(seen.measured).toBe(0);
  const token = listLayoutToken(items.get('p10')!, items);
  expect(seen.measured).toBe(1);
  // Another number of the same width has the same token: the token does not name the text.
  expect(listLayoutToken(items.get('p11')!, items)).toBe(token);
  // Another version of the story keeps what its items were measured to.
  const next = new Map(items);
  registerListGeometry(next, measurer);
  expect(listLayoutToken(next.get('p10')!, next)).toBe(token);
  expect(seen.measured).toBe(2);
});

test('a story that was not registered keys on the text of its markers', () => {
  const items = story(2);
  const item = items.get('p10')!;
  expect(listLayoutToken(item, items)).toBe('text:10');
  expect(listLayoutToken(item, undefined)).toBe('text:10');
  expect(listItemToken(undefined, items)).toBe('');
  registerListGeometry(items, counting().measurer);
  expect(listLayoutToken(item, items)).not.toBe('text:10');
  // The same item in a story of its own, such as a header, stays on its text.
  expect(listLayoutToken(item, new Map([['p10', item]]))).toBe('text:10');
});

test('another measurer and a face that loaded later measure again', () => {
  const items = story(1);
  const item = items.get('p10')!;
  let scale = 1;
  const { measurer } = counting(() => scale);
  registerListGeometry(items, measurer);
  const token = listLayoutToken(item, items);
  scale = 2;
  refreshMeasuredFaces(measurer);
  registerListGeometry(items, measurer);
  const wider = listLayoutToken(item, items);
  expect(wider).not.toBe(token);
  registerListGeometry(items, counting().measurer);
  expect(listLayoutToken(item, items)).toBe(token);
});
