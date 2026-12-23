// Floating VML text art (a text watermark) and VML picture colour adjustments.
//
// The markup below is the usual shape of a diagonal, half
// transparent text watermark and of a washed-out picture watermark.

import { describe, expect, test } from 'bun:test';
import { projectDrawingsInPart, type DrawingProjection } from '../package/drawing-projection.ts';
import { readOoxmlPart, type OoxmlPart } from '../package/ooxml-tree.ts';
import { legacyRotationDegrees } from '../package/legacy-vml-values.ts';

const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
  'xmlns:w10="urn:schemas-microsoft-com:office:word" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

const TEMPLATE =
  '<v:shapetype id="_x0000_t136" coordsize="21600,21600" o:spt="136" adj="10800" path="m@7,l@8,m@5,21600l@6,21600e"><v:formulas><v:f eqn="sum #0 0 10800"/><v:f eqn="prod #0 2 1"/><v:f eqn="sum 21600 0 @1"/><v:f eqn="sum 0 0 @2"/><v:f eqn="sum 21600 0 @3"/><v:f eqn="if @0 @3 0"/><v:f eqn="if @0 21600 @1"/><v:f eqn="if @0 0 @2"/><v:f eqn="if @0 @4 21600"/><v:f eqn="mid @5 @6"/><v:f eqn="mid @8 @5"/><v:f eqn="mid @7 @8"/><v:f eqn="mid @6 @7"/><v:f eqn="sum @6 0 @5"/></v:formulas><v:path textpathok="t" o:connecttype="custom" o:connectlocs="@9,0;@10,10800;@11,21600;@12,10800" o:connectangles="270,180,90,0"/><v:textpath on="t" fitshape="t"/><v:handles><v:h position="#0,bottomRight" xrange="6629,14971"/></v:handles><o:lock v:ext="edit" text="t" shapetype="t"/></v:shapetype>';

const STYLE =
  'position:absolute;margin-left:0;margin-top:0;width:412.4pt;height:247.45pt;rotation:315;' +
  'z-index:-251657216;mso-position-horizontal:center;mso-position-horizontal-relative:margin;' +
  'mso-position-vertical:center;mso-position-vertical-relative:margin';

function header(run: string): OoxmlPart {
  const loaded = readOoxmlPart(`<w:hdr ${NS}><w:p><w:r>${run}</w:r></w:p></w:hdr>`, {
    name: '/word/header1.xml',
    contentType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml',
  });
  if (!loaded.ok) throw new Error(loaded.reason);
  return loaded.part;
}

function watermark(
  options: { style?: string; attributes?: string; children?: string; path?: string } = {}
): string {
  return (
    `<w:pict>${TEMPLATE}<v:shape id="PowerPlusWaterMarkObject1" o:spid="_x0000_s1025" type="#_x0000_t136" ` +
    `style="${options.style ?? STYLE}" o:allowincell="f" ${options.attributes ?? 'fillcolor="silver" stroked="f"'}>` +
    `${options.children ?? '<v:fill opacity=".5"/>'}` +
    `${options.path ?? '<v:textpath style="font-family:&quot;Calibri&quot;;font-size:1pt" string="DRAFT"/>'}` +
    '<w10:wrap anchorx="margin" anchory="margin"/></v:shape></w:pict>'
  );
}

const projected = (run: string): DrawingProjection[] => projectDrawingsInPart(header(run));

describe('VML text art', () => {
  test('a rotated, translucent text watermark projects its text behind the page', () => {
    const [art] = projected(watermark());
    expect(art?.textArt).toEqual({
      text: 'DRAFT',
      fontFamily: 'Calibri',
      bold: false,
      italic: false,
      fillHex: 'C0C0C0',
      fillAlpha: 0.5,
      strokeHex: null,
      strokeAlpha: 1,
      strokeWidthPt: 0,
      rotationDegrees: 315,
    });
    expect(art?.legacyGraphic).toBeUndefined();
    expect(art?.wrap).toBe('behind');
    expect(art?.position?.horizontal).toMatchObject({ relativeFrom: 'margin', align: 'center' });
    expect(art?.position?.vertical).toMatchObject({ relativeFrom: 'margin', align: 'center' });
    expect(art?.extentEmu).toEqual({
      cx: Math.round(412.4 * 12700),
      cy: Math.round(247.45 * 12700),
    });
  });

  test('bold, italic, an outline and a percentage opacity are read', () => {
    const [art] = projected(
      watermark({
        attributes: 'fillcolor="#1F4E79" strokecolor="red" strokeweight="1pt"',
        children: '<v:fill opacity="25%"/>',
        path: '<v:textpath style="font-family:Arial;font-size:72pt;font-weight:bold;font-style:italic" string="Copy"/>',
      })
    );
    expect(art?.textArt).toMatchObject({
      text: 'Copy',
      fontFamily: 'Arial',
      bold: true,
      italic: true,
      fillHex: '1F4E79',
      fillAlpha: 0.25,
      strokeHex: 'FF0000',
      strokeWidthPt: 1,
    });
  });

  test('text art says all that the markup does, and takes the default for what is not readable', () => {
    const read = (options: Parameters<typeof watermark>[0]) =>
      projected(watermark(options))[0]?.textArt;
    const path = (string: string, style = '') =>
      `<v:textpath style="font-family:Calibri;${style}" string="${string}"/>`;
    expect(read({ children: '<v:fill type="gradient" color2="red"/>' })?.gradient).toMatchObject({
      stops: [
        { offset: 0, hex: 'FF0000' },
        { offset: 1, hex: 'C0C0C0' },
      ],
      shade: { kind: 'linear', angleDegrees: 90 },
    });
    expect(
      read({ children: '<v:shadow on="t" color="blue" offset="1pt,3pt"/>' })?.shadow
    ).toMatchObject({ dxEmu: 12_700, dyEmu: 38_100, hex: '0000FF' });
    expect(read({ path: path('two&#10;lines&#10;') })?.text).toBe('two\nlines');
    expect(read({ path: path('X', 'v-text-align:right') })?.align).toBe('right');
    expect(read({ children: '<v:fill opacity="2"/>' })?.fillAlpha).toBe(1);
    expect(read({ style: STYLE.replace('rotation:315', 'rotation:x') })?.rotationDegrees).toBe(0);
  });

  test('text art without text draws nothing', () => {
    const path = '<v:textpath style="font-family:Calibri" string="   "/>';
    expect(projected(watermark({ path }))).toEqual([]);
  });

  test('every text path shows its text, floating and on the line', () => {
    const shape = (number: number, style: string) =>
      `<w:pict><v:shape id="title" type="#_x0000_t${number}" style="${style}" ` +
      'fillcolor="black"><v:textpath style="font-family:Cambria;font-size:24pt" ' +
      'string="Title"/></v:shape></w:pict>';
    for (let number = 136; number <= 175; number += 1)
      for (const style of ['', 'position:absolute;']) {
        const [art] = projected(shape(number, `${style}width:238.8pt;height:27.6pt`));
        expect(art?.kind).toBe(style ? 'anchored' : 'inline');
        expect(art?.textArt).toMatchObject({ text: 'Title', fontFamily: 'Cambria' });
        const { guides, fontSizePt } = art!.textArt!;
        // On a line of its own the text has its size. Between two it takes the room.
        if (number >= 144 && number <= 147) expect(fontSizePt).toBe(24);
        else if (number !== 136) expect(guides!.length % 2).toBe(0);
      }
  });

  test('text art in a group stands where its member does', () => {
    const [group] = projected(
      '<w:pict><v:group style="width:200pt;height:100pt" coordsize="2000,1000">' +
        '<v:rect style="position:absolute;left:0;top:0;width:500;height:500" fillcolor="red"/>' +
        '<v:shape type="#_x0000_t138" style="position:absolute;left:1000;top:500;width:1000;height:500" fillcolor="blue">' +
        '<v:textpath style="font-family:Cambria" string="In a group"/></v:shape></v:group></w:pict>'
    );
    expect(group?.vectorShape?.components).toHaveLength(1);
    const [member] = group!.groupTextArts!;
    expect(member!.textArt).toMatchObject({ text: 'In a group', fillHex: '0000FF' });
    expect(member!.sizeEmu).toEqual({ cx: 1_270_000, cy: 635_000 });
    expect(member!.matrix.map((value) => Math.round(value))).toEqual([
      1, 0, 0, 1, 1_270_000, 635_000,
    ]);
  });

  test('every other shape turns too', () => {
    const rect =
      '<w:pict><v:rect style="position:absolute;width:72pt;height:36pt;rotation:30" fillcolor="red"/></w:pict>';
    const [turned] = projected(rect);
    const [first, second] = turned!.vectorShape!.components[0]!.subpathsEmu[0]!;
    expect(first!.y).not.toBe(second!.y);
  });

  test('rotation spellings normalise to clockwise degrees', () => {
    expect(legacyRotationDegrees('315')).toBe(315);
    expect(legacyRotationDegrees('-45')).toBe(315);
    expect(legacyRotationDegrees(`${90 * 65536}fd`)).toBe(90);
    expect(legacyRotationDegrees('nope')).toBeNaN();
  });
});

describe('VML picture colour adjustments', () => {
  const picture = (attributes: string) =>
    '<w:pict><v:shape id="WordPictureWatermark1" type="#_x0000_t75" ' +
    `style="${STYLE.replace('rotation:315;', '')}" o:allowincell="f">` +
    `<v:imagedata r:id="rId1" o:title="" ${attributes}/>` +
    '<w10:wrap anchorx="margin" anchory="margin"/></v:shape></w:pict>';

  test('washout gain and black level become picture brightness and contrast', () => {
    const [image] = projected(picture('gain="19661f" blacklevel="22938f"'));
    expect(image?.picture?.embeddedRelationshipId).toBe('rId1');
    expect(image?.effects.brightness).toBeCloseTo(70, 1);
    expect(image?.effects.contrast).toBeCloseTo(-70, 1);
    expect(image?.wrap).toBe('behind');
  });

  test('grayscale and black-and-white flags carry over', () => {
    const [image] = projected(picture('grayscale="t" bilevel="t"'));
    expect(image?.effects).toMatchObject({ grayscale: true, bilevel: 0.5 });
  });

  test('an unreadable adjustment leaves the picture as it is', () => {
    for (const adjustment of ['gain="lots"', 'blacklevel="3"']) {
      const [plain] = projected(picture(adjustment));
      expect(plain!.groupPicture).not.toBeNull();
      expect(plain!.groupPicture!.effects).toBeUndefined();
    }
  });
});
