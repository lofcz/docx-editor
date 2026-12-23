// A placeholder for a picture that the host still loads: a real PNG that knows its address.

import { describe, expect, test } from 'bun:test';
import { extentWithin, pendingPictureBytes, pendingPictureOf } from '../package/pending-picture.ts';
import { sniffImageMime, validateRasterHeader } from '../package/image-resources.ts';
import { validateEmbeddedImageBytes } from '../package/drawing-package-edit.ts';

const picture = {
  source: 'https://page.example/a%20b.jpg?x=1',
  stated: 'width',
  maxCx: 5_760_000,
  maxCy: 8_890_000,
} as const;

describe('a pending picture', () => {
  test('is a valid PNG of one pixel and reads back what it stands for', () => {
    const bytes = pendingPictureBytes(picture)!;
    expect(sniffImageMime(bytes)).toBe('image/png');
    expect(validateRasterHeader(bytes, 'image/png')).toMatchObject({
      pixelWidth: 1,
      pixelHeight: 1,
    });
    expect(validateEmbeddedImageBytes(bytes, 'image/png')).toBe(true);
    expect(pendingPictureOf(bytes)).toEqual(picture);
  });

  test('has checksums that a decoder accepts', () => {
    const bytes = pendingPictureBytes(picture)!;
    const view = new DataView(bytes.buffer);
    const types: string[] = [];
    let pixels = new Uint8Array(0);
    for (let at = 8; at < bytes.length;) {
      const length = view.getUint32(at);
      types.push(String.fromCharCode(...bytes.subarray(at + 4, at + 8)));
      expect(Bun.hash.crc32(bytes.subarray(at + 4, at + 8 + length))).toBe(
        view.getUint32(at + 8 + length)
      );
      if (types.at(-1) === 'IDAT') pixels = bytes.slice(at + 8, at + 8 + length);
      at += length + 12;
    }
    expect(types).toEqual(['IHDR', 'tEXt', 'IDAT', 'IEND']);
    // Deflate data behind the two bytes of the zlib header: a filter byte and the pixel.
    expect([...Bun.inflateSync(pixels.subarray(2, -4))]).toEqual([0, 0xe8]);
    expect(new DataView(pixels.buffer).getUint32(pixels.length - 4)).toBe(
      Bun.hash.adler32(Uint8Array.of(0, 0xe8))
    );
  });

  test('stands for web addresses only, and another PNG stands for none', () => {
    for (const source of ['data:image/png;base64,AAAA', 'file:///C:/a.png', 'https://a.example/ b'])
      expect(pendingPictureBytes({ ...picture, source })).toBeNull();
    const bytes = pendingPictureBytes(picture)!;
    const other = bytes.slice();
    other[45] = 0x20;
    expect(pendingPictureOf(other)).toBeNull();
    expect(pendingPictureOf(bytes.subarray(0, 60))).toBeNull();
  });

  test('an extent only shrinks into its room, in its own shape', () => {
    expect(extentWithin(400, 200, 1000, 1000)).toEqual({ cx: 400, cy: 200 });
    expect(extentWithin(4000, 2000, 1000, 1000)).toEqual({ cx: 1000, cy: 500 });
    expect(extentWithin(2000, 4000, 1000, 1000)).toEqual({ cx: 500, cy: 1000 });
  });
});
