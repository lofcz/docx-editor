// A shape is never left out: an outline drawn by path or named by number, the box of one that
// cannot be read, groups in groups with their turns, and the text and pictures in all of them.

import { describe, expect, test } from 'bun:test';
import { projectDrawingsInPart } from '../package/drawing-projection.ts';
import { readOoxmlPart } from '../package/ooxml-tree.ts';
import { vmlPathGeometry } from '../package/legacy-vml-path.ts';
import { expectDrawn } from './legacy-vml-refusal.ts';

const EMU = 12_700;
const NS =
  'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" ' +
  'xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:office" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"';

function all(shapes: string) {
  const read = readOoxmlPart(
    `<w:document ${NS}><w:body><w:p><w:r><w:pict>${shapes}</w:pict></w:r></w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'app/xml' }
  );
  if (!read.ok) throw new Error(read.reason);
  return projectDrawingsInPart(read.part);
}
const project = (shapes: string) => expectDrawn(all(shapes));

const text = (words: string) =>
  `<v:textbox><w:txbxContent><w:p><w:r><w:t>${words}</w:t></w:r></w:p></w:txbxContent></v:textbox>`;
const FLOAT = 'position:absolute;margin-left:10pt;margin-top:20pt;width:100pt;height:50pt';
const points = (value: { readonly x: number; readonly y: number }) => [
  Math.round((value.x / EMU) * 10) / 10,
  Math.round((value.y / EMU) * 10) / 10,
];

describe('the path language', () => {
  const commands = (path: string, formulas: readonly number[] = []) =>
    (vmlPathGeometry(path, formulas, [100, 100], [0, 0]) ?? []).map((part) => [
      part.fill,
      part.stroke,
      part.commands.map(({ op, args }) => [op, ...args.map((value) => Number(value) / 100)]),
    ]);

  test('lines, curves, relative steps, omitted numbers and formulas', () => {
    expect(commands('m,l@0,r,5xe', [40])).toEqual([
      ['norm', true, [['M', 0, 0], ['L', 40, 0], ['L', 40, 5], ['Z']]],
    ]);
    expect(commands('m10,10v0,5,5,10,10,10e')).toEqual([
      [
        'norm',
        true,
        [
          ['M', 10, 10],
          ['C', 10, 15, 15, 20, 20, 20],
        ],
      ],
    ]);
  });

  test('each part has its own fill and outline', () => {
    expect(commands('m,l9,9nfem,l9,nse').map(([fill, stroke]) => [fill, stroke])).toEqual([
      ['none', true],
      ['norm', false],
    ]);
  });

  test('quarters of an ellipse turn from across to down', () => {
    const [[, , [, first, second]]] = commands('m0,10qx10,0,20,10e') as never as [
      [string, boolean, (readonly (string | number)[])[]],
    ];
    expect(first!.slice(-2)).toEqual([10, 0]);
    expect(first![2]).toBe(10);
    expect(second!.slice(-2)).toEqual([20, 10]);
    expect(second![1]).toBe(10);
  });

  test('arcs of a box go clockwise with w and the other way with a', () => {
    const sweep = (path: string) => {
      const [[, , list]] = commands(path) as never as [[string, boolean, (string | number)[][]]];
      return (Number(list.find(([op]) => op === 'A')![4]) * 100) / 60_000;
    };
    expect(sweep('wr0,0,100,100,100,50,50,100e')).toBe(90);
    expect(sweep('ar0,0,100,100,100,50,50,100e')).toBe(-270);
    expect(sweep('al50,50,50,50,0,23592960e')).toBe(360);
  });
});

describe('outlines', () => {
  test('a scroll without its template has the outline of its number, and keeps its text', () => {
    const { textboxStory, vectorShape } = project(
      `<v:shape type="#_x0000_t98" style="${FLOAT}">${text('Words')}</v:shape>`
    );
    expect(textboxStory?.chromeByVector).toBe(true);
    // The body and the rolls, with the lines inside them.
    expect(vectorShape!.components.length).toBeGreaterThan(1);
  });

  test('a wave drawn by curves keeps them', () => {
    const { textboxStory } = project(
      `<v:shape style="${FLOAT}" coordsize="100,50" path="m0,10c30,0,60,20,100,10l100,40c60,50,30,30,0,40xe">${text('Draw')}</v:shape>`
    );
    const outline = textboxStory!.legacyFrame!.outline as { subpaths: readonly unknown[][] };
    expect(outline.subpaths[0]!.length).toBeGreaterThan(10);
  });

  test('a shape that cannot be read has its box, its colours and its text', () => {
    const { textboxStory } = project(
      `<v:shape type="#nowhere" style="${FLOAT};mso-new-thing:1" path="hello" fillcolor="red" new="1">` +
        `${text('Still here')}<v:unknown/></v:shape>`
    );
    expect(textboxStory).toMatchObject({ fillHex: 'FF0000', strokeHex: '000000' });
    const plain = project(`<v:shape style="${FLOAT};odd:1" path="hello" fillcolor="red"/>`);
    expect(plain.vectorShape!.components[0]!.subpathsEmu[0]!.map(points)).toEqual([
      [0, 0],
      [100, 0],
      [100, 50],
      [0, 50],
    ]);
  });

  test('a shape without size, text or picture draws nothing', () => {
    expect(all('<v:shape style="position:absolute" path="hello"/>')).toEqual([]);
  });
});

describe('groups in groups', () => {
  const rect = (style: string, inner = '') => `<v:rect style="${style}">${inner}</v:rect>`;
  const group = (style: string, coords: string, inner: string) =>
    `<v:group style="${style}" ${coords}>${inner}</v:group>`;

  test('each group has its own origin and scale', () => {
    const { vectorShape, groupTextboxes } = project(
      group(
        FLOAT,
        'coordorigin="100,100" coordsize="1000,500"',
        group(
          'left:600;top:350;width:500;height:250',
          'coordorigin="0,0" coordsize="10,5"',
          rect('left:5;top:0;width:5;height:5;mso-odd:1', text('Deep'))
        )
      )
    );
    expect(groupTextboxes).toHaveLength(1);
    expect(groupTextboxes![0]!.frameEmu).toEqual({
      x: 75 * EMU,
      y: 25 * EMU,
      cx: 25 * EMU,
      cy: 25 * EMU,
    });
    expect(vectorShape!.components[0]!.subpathsEmu[0]!.map(points)[0]).toEqual([75, 25]);
  });

  test('a turned group turns its members about its own centre, with their text', () => {
    const { vectorShape, groupTextboxes } = project(
      group(
        `${FLOAT};rotation:90`,
        'coordsize="100,50"',
        group(
          'left:0;top:0;width:100;height:50;rotation:90',
          'coordsize="100,50"',
          rect('left:0;top:0;width:20;height:10', text('Turned')) + '<v:unknown/>'
        )
      )
    );
    // The inner turn is on the members; the outer one is that of the whole drawing.
    expect(groupTextboxes![0]!.rotationDegrees).toBe(180);
    const corners = vectorShape!.components[0]!.subpathsEmu[0]!.map(points);
    expect(corners).toContainEqual([100, 50]);
    expect(corners).toContainEqual([80, 40]);
  });

  test('all pictures of a group show, in the order of the file', () => {
    const picture = (id: string, left: number) =>
      `<v:shape type="#_x0000_t75" style="left:${left};top:0;width:40;height:50;odd:1"><v:imagedata r:id="${id}"/></v:shape>`;
    const { groupPicture, groupPictureLayers, vectorShape } = project(
      group(
        FLOAT,
        'coordsize="100,50"',
        picture('rId1', 0) + rect('left:0;top:0;width:9;height:9') + picture('rId2', 50)
      )
    );
    expect(groupPicture?.embeddedRelationshipId).toBe('rId1');
    expect(groupPictureLayers?.map((layer) => layer.embeddedRelationshipId)).toEqual(['rId2']);
    expect(vectorShape!.components[0]!.picturesBelow).toBe(1);
  });
});

describe('arrowheads', () => {
  const heads = (shapes: string) =>
    all(shapes).flatMap(({ vectorShape }) =>
      (vectorShape?.components ?? []).flatMap(({ arrowheadsEmu = [] }) =>
        arrowheadsEmu.map(([tip]) => points(tip!))
      )
    );

  test('each kind of head stands at its end of a line', () => {
    for (const kind of ['block', 'classic', 'diamond', 'oval', 'open'])
      expect(
        heads(
          `<v:line style="position:absolute" from="0,0" to="100pt,0"><v:stroke startarrow="${kind}" endarrow="${kind}"/></v:line>`
        )
      ).toHaveLength(2);
    expect(
      heads(
        '<v:line style="position:absolute" from="0,0" to="100pt,0"><v:stroke endarrow="block"/></v:line>'
      )
    ).toEqual([[100, 0]]);
  });

  test('lines of a group and bent connectors have them too', () => {
    const line =
      '<v:line style="position:absolute" from="0,0" to="100,100"><v:stroke startarrow="block" endarrow="block"/></v:line>';
    const bent =
      '<v:shape type="#_x0000_t34" style="position:absolute;left:0;top:0;width:100;height:100" adj="10800"><v:stroke endarrow="block"/></v:shape>';
    const group = (member: string) =>
      `<v:group style="${FLOAT}" coordorigin="0,0" coordsize="200,100">${member}</v:group>`;
    expect(heads(group(line))).toEqual([
      [0, 0],
      [50, 50],
    ]);
    expect(heads(group(bent))).toEqual([[50, 50]]);
  });
});
