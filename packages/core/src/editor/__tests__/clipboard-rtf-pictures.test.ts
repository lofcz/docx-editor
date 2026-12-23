// Pictures of a word processor's clipboard: the HTML names files, the RTF holds the bytes.

import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { projectExternalHtml } from '../clipboard-html-read.ts';
import { rtfForPictures, rtfPictureBytes, rtfPictures } from '../clipboard-rtf-pictures.ts';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { serializeOoxmlPart } from '../../store/package/ooxml-tree.ts';

const PNG = [
  '89504e470d0a1a0a0000000d4948445200000001000000010806000000' +
    '1f15c4890000000d4944415478da63f8cfc0f01f0005000201fc5a9a7d0000000049454e44ae426082',
  '89504e470d0a1a0a0000000d4948445200000002000000010806000000' +
    'f42222710000000d4944415478da63f8cfc0f01f0005000201fc5a9a7d0000000049454e44ae426082',
];
const bytesOf = (hex: string) => Uint8Array.from(hex.match(/../g)!, (pair) => parseInt(pair, 16));
const lines = (hex: string) => hex.replace(/(.{64})/g, '$1\r\n');

const inline = (id: number, hex: string) =>
  `{\\*\\shppict{\\pict{\\*\\picprop\\shplid${id}{\\sp{\\sn shapeType}{\\sv 75}}}\\picw26\\pich26` +
  `\\pngblip\\bliptag-12{\\*\\blipuid 00112233445566778899aabbccddeeff}${lines(hex)}}}` +
  `{\\nonshppict{\\pict\\picw26\\wmetafile8 0100090000}}`;
const floating = (id: number, hex: string) =>
  `{\\shp{\\*\\shpinst\\shpleft0\\shplid${id}{\\sp{\\sn pib}{\\sv {\\pict\\pngblip ${lines(hex)}}}}}` +
  `{\\shprslt{\\pict\\pngblip ${hex}}}}`;
const rtfOf = (...pictures: string[]) =>
  `{\\rtf1\\ansi{\\fonttbl{\\f0 Arial;}}\\pard Text \\{x\\} ${pictures.join('\\par text ')}\\par}`;

const vml = (id: string, spid: string, size: string) =>
  `<!--[if gte vml 1]><v:shape id="${id}" o:spid="_x0000_${spid}" type="#_x0000_t75" style='${size}'>` +
  '<v:imagedata src="file:///C:/clip_image001.png" o:title=""/></v:shape><![endif]-->';
const image = (id: string, file: string, more = 'width=40 height=20') =>
  `<![if !vml]><img ${more} src="file:///C:/${file}" v:shapes="${id}"><![endif]>`;

describe('the pictures of an RTF text', () => {
  test('are read once each, with the shape they belong to', () => {
    const rtf = rtfOf(inline(1025, PNG[0]!), floating(1026, PNG[1]!));
    const pictures = rtfPictures(rtf);
    expect(pictures.map((picture) => picture.shape)).toEqual(['i1025', 's1026']);
    expect(rtfPictureBytes(rtf, pictures[0]!, 1024)).toEqual(bytesOf(PNG[0]!));
    expect(rtfPictureBytes(rtf, pictures[1]!, 1024)).toEqual(bytesOf(PNG[1]!));
    expect(rtfPictureBytes(rtf, pictures[0]!, 8)).toBeNull();
  });

  test('are asked for only when the HTML shows a file of the source application', () => {
    const asked: string[] = [];
    const data = { getData: (type: string) => (asked.push(type), '{\\rtf1}') };
    expect(rtfForPictures('<p><img src="https://page.example/a.png"></p>', data)).toBeUndefined();
    expect(asked).toEqual([]);
    expect(rtfForPictures('<p><img width=4 src="file:///C:/a.png"></p>', data)).toBe('{\\rtf1}');
    expect(asked).toEqual(['text/rtf']);
  });
});

describe('a word processor paste', () => {
  function open(html: string, rtf: string) {
    const projected = projectExternalHtml(
      `<html xmlns:o="urn:schemas-microsoft-com:office:office"><body>${html}</body></html>`,
      { rtf }
    );
    if (!projected.ok) throw new Error(projected.reason);
    const read = readOoxmlPackage(projected.fragmentBytes);
    if (!read.ok) throw new Error(read.reason);
    return {
      xml: serializeOoxmlPart(read.package.parts.get(read.package.mainDocumentPart)!),
      media: [1, 2].map((at) => read.package.partBytes.get(`/word/media/image${at}.png`)),
    };
  }

  test('takes each picture by its shape, whatever the order, in the size of the shape', () => {
    const { xml, media } = open(
      `<p>a${vml('Obrázek_x0020_2', 'i1026', 'width:72pt;height:36pt')}${image('Obrázek_x0020_2', 'b.png')}</p>` +
        `<p>b${vml('Obrázek_x0020_1', 'i1025', 'width:30pt;height:15pt')}${image('Obrázek_x0020_1', 'a.png')}</p>`,
      rtfOf(inline(1025, PNG[0]!), inline(1026, PNG[1]!))
    );
    expect(media).toEqual([bytesOf(PNG[1]!), bytesOf(PNG[0]!)]);
    expect([...xml.matchAll(/<wp:extent cx="(\d+)" cy="(\d+)"/g)].map((m) => [m[1], m[2]])).toEqual(
      [
        ['914400', '457200'],
        ['381000', '190500'],
      ]
    );
  });

  test('takes them in order when the application names no shapes', () => {
    const plain = (hex: string) => `{\\pict\\pngblip ${hex}}`;
    const { media } = open(
      '<p><img src="file:///tmp/1.png"> <img src="file:///tmp/2.png"></p>',
      rtfOf(plain(PNG[0]!), plain(PNG[1]!))
    );
    expect(media).toEqual([bytesOf(PNG[0]!), bytesOf(PNG[1]!)]);
  });

  test('leaves out the pictures that pass the budget of a paste, and nothing else', () => {
    // Two pictures of 7 MiB: one fits into the budget of 12 MiB.
    const large = PNG[0]! + '00'.repeat(7 * 1024 * 1024);
    const { xml, media } = open(
      '<p>one<img src="file:///tmp/1.png"></p><p><b>two</b><img src="file:///tmp/2.png"></p>',
      rtfOf(`{\\pict\\pngblip ${large}}`, `{\\pict\\pngblip ${large}}`)
    );
    expect(media[0]?.length).toBe(large.length / 2);
    expect(xml.split('<w:drawing>').length - 1).toBe(1);
    expect(xml).toMatch(/<w:b\/><\/w:rPr><w:t>two</);
  });

  test('guesses nothing when the counts differ', () => {
    const { xml } = open(
      '<p>text<img src="file:///tmp/1.png"><img src="file:///tmp/2.png"></p>',
      rtfOf(`{\\pict\\pngblip ${PNG[0]!}}`)
    );
    expect(xml).not.toContain('<w:drawing>');
    expect(xml).toContain('text');
  });
});
