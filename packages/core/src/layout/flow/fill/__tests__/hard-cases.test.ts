// The wanted pages of the five cases that make pagination search. The numbers are what the block
// flow pass gives; the page filler has to give the same.

import { expect, test } from 'bun:test';
import { HARD_CASES, layoutPages, pageOutline } from './hard-cases-fixture.ts';

const outline = async (bytes: Uint8Array) => (await layoutPages(bytes)).map(pageOutline);

test('columns that a continuous section closes are balanced, and the text goes on below them', async () => {
  expect(await outline(HARD_CASES.balanced())).toEqual([
    [
      'a 4 lines from 0 @0,0 to 56',
      'b 1 lines from 0 @0,56 to 70',
      'c0 3 lines from 0 @0,70 to 112',
      'c1 3 lines from 0 @0,112 to 154',
      'c2 3 lines from 0 @0,154 to 196',
      'c3 3 lines from 0 @125,70 to 112',
      'c4 3 lines from 0 @125,112 to 154',
      'd 3 lines from 0 @125,154 to 196',
      'e 3 lines from 0 @0,196 to 238',
    ],
  ]);
});

test('a floating table goes on at the top of the next page, with the text beside it', async () => {
  expect(await outline(HARD_CASES.floatOverPages())).toEqual([
    ['a 6 lines from 0 @0,0 to 84', 'table rows 0..12 @0,84.1'],
    ['table rows 13..29 @0,0', 'b 20 lines from 0 @0,0 to 280'],
    ['b 20 lines from 430 @0,0 to 280'],
    ['b 6 lines from 1030 @0,0 to 84'],
  ]);
});

test('a keep chain longer than a page starts a new page and then breaks as needed', async () => {
  expect(await outline(HARD_CASES.keepChain())).toEqual([
    ['a 5 lines from 0 @0,0 to 70'],
    [
      'k0 1 lines from 0 @0,0 to 14',
      'k1 1 lines from 0 @0,14 to 28',
      'k2 1 lines from 0 @0,28 to 42',
      'k3 1 lines from 0 @0,42 to 56',
      'k4 1 lines from 0 @0,56 to 70',
      'k5 1 lines from 0 @0,70 to 84',
      'k6 1 lines from 0 @0,84 to 98',
      'k7 1 lines from 0 @0,98 to 112',
      'k8 1 lines from 0 @0,112 to 126',
      'k9 1 lines from 0 @0,126 to 140',
      'k10 1 lines from 0 @0,140 to 154',
      'k11 1 lines from 0 @0,154 to 168',
      'k12 1 lines from 0 @0,168 to 182',
      'k13 1 lines from 0 @0,182 to 196',
      'k14 1 lines from 0 @0,196 to 210',
      'k15 1 lines from 0 @0,210 to 224',
      'k16 1 lines from 0 @0,224 to 238',
      'k17 1 lines from 0 @0,238 to 252',
      'k18 1 lines from 0 @0,252 to 266',
      'k19 1 lines from 0 @0,266 to 280',
    ],
    [
      'k20 1 lines from 0 @0,0 to 14',
      'k21 1 lines from 0 @0,14 to 28',
      'k22 1 lines from 0 @0,28 to 42',
      'k23 1 lines from 0 @0,42 to 56',
      'k24 1 lines from 0 @0,56 to 70',
      'k25 1 lines from 0 @0,70 to 84',
      'k26 1 lines from 0 @0,84 to 98',
      'k27 1 lines from 0 @0,98 to 112',
      'k28 1 lines from 0 @0,112 to 126',
      'k29 1 lines from 0 @0,126 to 140',
      'z 3 lines from 0 @0,140 to 182',
    ],
  ]);
});

test('a note longer than a page leaves room for a line of text on each page it fills', async () => {
  expect(await outline(HARD_CASES.longNote())).toEqual([
    ['a 4 lines from 0 @0,0 to 56', 'b 2 lines from 0 @0,56 to 84', 'note opens, 182 pt'],
    ['c 1 lines from 0 @0,0 to 14', 'note goes on, 252 pt'],
    ['c 5 lines from 30 @0,0 to 70', 'note goes on, 196 pt'],
    ['c 20 lines from 180 @0,0 to 280'],
    ['c 20 lines from 780 @0,0 to 280'],
    ['c 14 lines from 1380 @0,0 to 196'],
  ]);
});

test('a raised table keeps the place that its anchor had before it moved the lines above', async () => {
  expect(await outline(HARD_CASES.raisedAnchor())).toEqual([
    ['a 12 lines from 0 @0,0 to 168', 'table rows 0..3 @0,56', 'b 8 lines from 0 @0,168 to 280'],
    ['b 12 lines from 240 @0,0 to 168'],
  ]);
});
