// A package that is read back in the same task is packed without compression.

import { expect, test } from 'bun:test';
import { inflateSync } from 'fflate';
import { readZip, strToU8, writeTransientZip, writeZip } from '../package/zip.ts';
import { storeInBlocks } from '../package/zip-write.ts';

function stored(data: Uint8Array): Uint8Array {
  const steps = storeInBlocks(data);
  for (;;) {
    const next = steps.next();
    if (next.done) return next.value;
  }
}

test('stored blocks are a deflate stream of the same data, at every block border', () => {
  for (const length of [0, 1, 65_534, 65_535, 65_536, 131_070, 200_001]) {
    const data = Uint8Array.from({ length }, (_, at) => (at * 31) & 0xff);
    const stream = stored(data);
    expect(stream.length).toBe(length + Math.max(1, Math.ceil(length / 65_535)) * 5);
    expect(Bun.inflateSync(stream)).toEqual(data);
    expect(inflateSync(stream)).toEqual(data);
  }
});

test('the reader of packages takes a transient archive like a compressed one', () => {
  const entries = new Map([
    ['/word/document.xml', strToU8('<w:document/>'.repeat(9000))],
    ['/word/media/image1.png', Uint8Array.from({ length: 70_000 }, (_, at) => at & 0xff)],
    ['/[Content_Types].xml', strToU8('<Types/>')],
  ]);
  const [plain, packed] = [readZip(writeTransientZip(entries)), readZip(writeZip(entries))];
  expect(plain.ok && packed.ok).toBe(true);
  expect(plain).toEqual(packed);
});
