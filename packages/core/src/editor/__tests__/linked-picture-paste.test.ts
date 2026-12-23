// Pictures that pasted web content names by address: a placeholder lands with the text, the host
// loads the bytes, and they join the paste in the history.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { mountPaginatedSurface } from '../paginated-surface.ts';
import { pendingPictureOf } from '../../store/package/pending-picture.ts';
import { pendingPictureSources } from '../../store/store/tree-package-pending-pictures.ts';
import type { ImageDecodePort } from '../../store/package/image-resources.ts';
import { validateRasterHeader } from '../../store/package/image-resources.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';
import { docx, paragraph, putCaret } from './paginated-surface-fixtures.ts';

/** The header of a PNG of this size; the decode port below reads nothing else. */
function png(width: number, height: number): Uint8Array {
  const bytes = Uint8Array.from(
    atob(
      'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNkYAAAAAYAAjCB0C8AAAAASUVORK5CYII='
    ),
    (character) => character.charCodeAt(0)
  );
  const view = new DataView(bytes.buffer);
  view.setUint32(16, width);
  view.setUint32(20, height);
  return bytes;
}
const decodePort: ImageDecodePort = {
  decode: async (bytes, mime) => {
    const { pixelWidth, pixelHeight } = validateRasterHeader(bytes, mime)!;
    return { pixelWidth, pixelHeight, dpiX: 96, dpiY: 96 };
  },
};

/** A host whose pictures arrive when the test says so. */
function host() {
  const waiting = new Map<string, (bytes: Uint8Array | null) => void>();
  const signals: AbortSignal[] = [];
  return {
    asked: () => [...waiting.keys()],
    signals,
    resolvePicture: (source: string, signal: AbortSignal) => {
      signals.push(signal);
      return new Promise<Uint8Array | null>((done) => waiting.set(source, done));
    },
    async arrive(source: string, bytes: Uint8Array | null) {
      waiting.get(source)!(bytes);
      for (let turn = 0; turn < 8; turn += 1) await Promise.resolve();
    },
  };
}

function open(
  options: Parameters<typeof mountPaginatedSurface>[2] = {},
  bytes = docx(paragraph('host text'))
) {
  const container = document.createElement('div');
  document.body.append(container);
  const mounted = mountPaginatedSurface(container, bytes, {
    imageDecodePort: decodePort,
    ...options,
  });
  if (!mounted.ok) throw new Error('mount');
  const { surface } = mounted;
  const pkg = () => surface.session.currentPackage();
  return {
    surface,
    pkg,
    xml: () => serializeOoxmlPart(surface.session.part()),
    extents: () =>
      [
        ...serializeOoxmlPart(surface.session.part()).matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g),
      ].map((match) => [Number(match[1]) / 9525, Number(match[2]) / 9525]),
    media: () =>
      [...pkg().partBytes].filter(([name]) => name.includes('/media/')).map(([, bytes]) => bytes),
  };
}

const HTML =
  '<h2>Head</h2><p>one <img src="https://page.example/a.png" width="100" height="50" alt="A &amp; B"></p>' +
  '<p>two <img src="https://page.example/b.png" width="200"></p><p>three <img src="https://page.example/c.png"></p>';

describe('a paste with pictures named by address', () => {
  test('lands whole at once and takes each picture when it comes, in one undo step', async () => {
    const own = host();
    const { surface, pkg, xml, extents, media } = open(own);
    putCaret(surface, 0);
    const before = xml();
    expect(surface.pasteRich('Head', HTML)).toBe(true);

    expect(xml()).toContain('three');
    expect(xml()).toContain('descr="A &amp; B"');
    expect(media().every((bytes) => pendingPictureOf(bytes) !== null)).toBe(true);
    expect(own.asked()).toEqual(['a', 'b', 'c'].map((name) => `https://page.example/${name}.png`));
    expect(extents()[0]).toEqual([100, 50]);

    await own.arrive('https://page.example/b.png', png(400, 100));
    await own.arrive('https://page.example/a.png', png(10, 10));
    // Typed between two pictures: a step of its own, which holds none of them.
    surface.type('x');
    await own.arrive('https://page.example/c.png', png(4000, 1000));
    expect(pendingPictureSources(pkg())).toEqual([]);
    // Both sides stated, the width stated, and none stated: the last one shrinks into the page.
    expect(extents().slice(0, 2)).toEqual([
      [100, 50],
      [200, 50],
    ]);
    const [width, height] = extents()[2]!;
    expect(width).toBeLessThan(700);
    expect(width! / height!).toBeCloseTo(4, 2);

    const complete = xml();
    surface.undo();
    expect(xml()).not.toContain('>x<');
    expect(pendingPictureSources(pkg())).toEqual([]);
    surface.undo();
    expect(xml()).toBe(before);
    expect(surface.session.canUndo?.() ?? false).toBe(false);
    surface.redo();
    expect(pendingPictureSources(pkg())).toEqual([]);
    expect(
      media()
        .map((bytes) => validateRasterHeader(bytes, 'image/png')!.pixelWidth)
        .sort()
    ).toEqual([10, 400, 4000]);
    surface.redo();
    expect(xml()).toBe(complete);
    surface.destroy();
  });

  test('an arriving picture is decoded once and leaves the text and the other steps alone', async () => {
    const own = host();
    const decodes: number[] = [];
    const counting: ImageDecodePort = {
      decode: (bytes, mime, ...rest) => {
        decodes.push(validateRasterHeader(bytes, mime)!.pixelWidth);
        return decodePort.decode(bytes, mime, ...rest);
      },
    };
    const { surface, media } = open({ ...own, imageDecodePort: counting });
    putCaret(surface, 0);
    surface.pasteRich(
      'one',
      '<p>one <img src="https://page.example/a.png" width="100" height="50"></p>'
    );
    surface.type('x');
    const part = surface.session.part();
    await own.arrive('https://page.example/a.png', png(400, 100));
    // The layout with the picture, and all that a second one would need.
    for (let turn = 0; turn < 5; turn += 1) await new Promise((done) => setTimeout(done, 20));
    expect(decodes.filter((width) => width === 400)).toHaveLength(1);
    // Both sides were stated: no node of the document changes for the picture.
    expect(surface.session.part()).toBe(part);
    const [picture] = media();
    expect(pendingPictureOf(picture!)).toBeNull();
    surface.undo();
    expect(media()[0]).toBe(picture!);
    surface.destroy();
  });

  test('undo and redo put the caret where the paste was, also when its pictures came later', async () => {
    const own = host();
    const { surface } = open(own);
    putCaret(surface, 4);
    const caret = () => surface.state().selection.head;
    const before = caret();
    surface.pasteRich('Head', HTML);
    const after = caret();
    expect(after).not.toEqual(before);
    for (const name of ['a', 'b', 'c'])
      await own.arrive(`https://page.example/${name}.png`, png(40, 10));
    surface.undo();
    expect(caret()).toEqual(before);
    surface.redo();
    expect(caret()).toEqual(after);
    surface.destroy();
  });

  test('a picture that comes while somebody types changes neither the steps nor the armed format', async () => {
    const run = async (arrives: boolean) => {
      const own = host();
      const { surface, xml } = open(own);
      const picture = async (name: string) => {
        if (arrives) await own.arrive(`https://page.example/${name}.png`, png(40, 10));
      };
      putCaret(surface, 0);
      surface.pasteRich('Head', HTML);
      surface.type('p');
      await picture('a');
      surface.type('q ');
      expect(surface.toggleRunProperty('b')).toBeNull();
      await picture('b');
      surface.type('r');
      expect(xml()).toMatch(/<w:b\/>.{0,80}<w:t[^>]*>r</);
      const trail: string[] = [];
      for (let step = 0; step < 5; step += 1) {
        surface.undo();
        trail.push(surface.session.bodyText());
      }
      surface.destroy();
      return trail;
    };
    const trail = await run(true);
    expect(trail).toEqual(await run(false));
    expect(trail.at(-1)).toBe('host text');
  });

  test('a picture that comes after the undo waits in the redo step', async () => {
    const own = host();
    const { surface, pkg, xml } = open(own);
    putCaret(surface, 0);
    const before = xml();
    surface.pasteRich('Head', HTML);
    surface.undo();
    await own.arrive('https://page.example/a.png', png(10, 10));
    expect(xml()).toBe(before);
    surface.redo();
    expect(pendingPictureSources(pkg())).toEqual([
      'https://page.example/b.png',
      'https://page.example/c.png',
    ]);
    surface.destroy();
    expect(own.signals.every((signal) => signal.aborted)).toBe(true);
  });

  test('a file with a placeholder is opened without a word to its address', async () => {
    const first = host();
    const { surface } = open(first);
    putCaret(surface, 0);
    surface.pasteRich('Head', HTML);
    await first.arrive('https://page.example/b.png', null);
    const saved = await surface.save();
    surface.destroy();
    const read = readOoxmlPackage(saved);
    if (!read.ok) throw new Error(read.reason);
    const second = host();
    const again = open(second, saved);
    expect(pendingPictureSources(again.pkg())).toHaveLength(3);
    expect(second.asked()).toEqual([]);
    // A paste in it loads its own pictures, and a placeholder of the same address with them.
    putCaret(again.surface, 0);
    again.surface.pasteRich('y', '<p>y <img src="https://page.example/a.png" width="20"></p>');
    expect(second.asked()).toEqual(['https://page.example/a.png']);
    await second.arrive('https://page.example/a.png', png(10, 10));
    expect(pendingPictureSources(again.pkg())).toHaveLength(2);
    again.surface.destroy();
  });

  test('without a host that loads pictures they are left out, and nothing is fetched', () => {
    const { surface, xml, media } = open();
    putCaret(surface, 0);
    surface.pasteRich('Head', HTML);
    expect(xml()).toContain('three');
    expect(xml()).not.toContain('<w:drawing>');
    expect(media()).toEqual([]);
    surface.destroy();
  });
});

describe('the room of a paste', () => {
  test('a table and a picture of a wide page stay within the text', () => {
    const own = host();
    const { surface, extents, xml } = open(own);
    putCaret(surface, 0);
    surface.pasteRich(
      'x',
      '<table style="width:1200px"><colgroup><col width="300"><col width="900"></colgroup><tr><td>a</td>' +
        '<td><img src="https://page.example/d.png" width="1000" height="500"></td></tr></table>'
    );
    const [first, second] = [...xml().matchAll(/<w:gridCol w:w="(\d+)"/g)].map((match) =>
      Number(match[1])
    );
    const room = surface.layout().pages[0]!.contentBox?.width ?? 468;
    expect(first! + second!).toBeLessThanOrEqual(Math.ceil(room * 20));
    expect(second! / first!).toBeCloseTo(3, 1);
    expect(extents()[0]![0]! * 0.75 + 10.8).toBeLessThanOrEqual(second! / 20 + 0.5);
    surface.destroy();
  });
});
