// Random documents whose headers and footers hold pictures and a table that body text runs around.

import { layoutContext, load } from '../../__tests__/anchored-drawing-test-fixtures.ts';
import { createFixedMeasurer, layoutHeaderFooterStory, type PageFurniture } from '../../index.ts';
import { document } from './document-stories.ts';
import { randomFrom } from './toy-story.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
const PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const PAGE = { width: 300, left: 10, right: 10, top: 15, bottom: 15 };

const measurer = createFixedMeasurer(6, 14);
const emu = (points: number): number => Math.round(points * 12_700);
const run = (text: string): string => `<w:r><w:t>${text}</w:t></w:r>`;

interface Standing {
  readonly wrap: 'square' | 'topAndBottom' | 'none';
  /** From the edges of the sheet, or to its inner or outer side. */
  readonly x: number | 'inside' | 'outside';
  readonly y: number;
  readonly width: number;
  readonly height: number;
}

function picture(id: number, { wrap, x, y, width, height }: Standing): string {
  const around = {
    square: '<wp:wrapSquare wrapText="bothSides"/>',
    topAndBottom: '<wp:wrapTopAndBottom/>',
    none: '<wp:wrapNone/>',
  }[wrap];
  const across =
    typeof x === 'number'
      ? `<wp:positionH relativeFrom="page"><wp:posOffset>${emu(x)}</wp:posOffset></wp:positionH>`
      : `<wp:positionH relativeFrom="margin"><wp:align>${x}</wp:align></wp:positionH>`;
  const size = `cx="${emu(width)}" cy="${emu(height)}"`;
  return (
    `<w:r><w:drawing><wp:anchor distT="0" distB="0" distL="0" distR="0" simplePos="0" behindDoc="0" locked="0" allowOverlap="1" layoutInCell="1" relativeHeight="${id}">` +
    `<wp:simplePos x="0" y="0"/>${across}<wp:positionV relativeFrom="page"><wp:posOffset>${emu(y)}</wp:posOffset></wp:positionV>` +
    `<wp:extent ${size}/>${around}<wp:docPr id="${id}" name="p${id}"/>` +
    `<a:graphic><a:graphicData uri="${PIC}"><pic:pic><pic:nvPicPr><pic:cNvPr id="${id}" name=""/><pic:cNvPicPr/></pic:nvPicPr><pic:blipFill><a:blip r:embed="rId1"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>` +
    `<pic:spPr><a:xfrm><a:ext ${size}/></a:xfrm><a:prstGeom prst="rect"/></pic:spPr></pic:pic></a:graphicData></a:graphic></wp:anchor></w:drawing></w:r>`
  );
}

const table = (x: number, y: number): string =>
  `<w:tbl><w:tblPr><w:tblpPr w:vertAnchor="page" w:horzAnchor="page" w:tblpX="${x * 20}" w:tblpY="${y * 20}"/><w:tblW w:w="1600" w:type="dxa"/><w:tblLayout w:type="fixed"/></w:tblPr>` +
  `<w:tblGrid><w:gridCol w:w="1600"/></w:tblGrid><w:tr><w:trPr><w:trHeight w:val="900" w:hRule="exact"/></w:trPr><w:tc><w:tcPr><w:tcW w:w="1600" w:type="dxa"/></w:tcPr><w:p>${run('Table')}</w:p></w:tc></w:tr></w:tbl>`;

function story(kind: 'hdr' | 'ftr', name: string, objects: string, height: number) {
  const owner = `/word/${kind === 'hdr' ? 'header' : 'footer'}${name}.xml`;
  const [tables, pictures] = objects.startsWith('<w:tbl>') ? [objects, ''] : ['', objects];
  const part = load(
    `<w:${kind} xmlns:w="${W}" xmlns:wp="${WP}" xmlns:a="${A}" xmlns:pic="${PIC}" xmlns:r="${R}">${tables}<w:p>${pictures}${run(name)}</w:p></w:${kind}>`,
    owner
  );
  return layoutHeaderFooterStory(
    part,
    PAGE.width - PAGE.left - PAGE.right,
    measurer,
    'standing',
    undefined,
    undefined,
    undefined,
    128,
    undefined,
    undefined,
    layoutContext(part, owner),
    undefined,
    undefined,
    {
      pageNumber: 1,
      pageWidth: PAGE.width,
      pageHeight: height,
      marginLeft: PAGE.left,
      marginRight: PAGE.right,
      marginTop: PAGE.top,
      marginBottom: PAGE.bottom,
      storyDistance: 5,
    }
  );
}

/** The document of a seed, with objects in some of the headers and footers of its sections. */
export function standingDocument(seed: number) {
  const made = document(seed, { sections: true, columns: seed % 3 === 0, headers: true });
  const random = randomFrom(seed + 7000);
  const share = (percent: number): boolean => random(100) < percent;
  let id = 0;
  const objects = (kind: 'hdr' | 'ftr'): string => {
    const y = kind === 'hdr' ? 10 + random(50) : 130 + random(50);
    if (share(20)) return table(random(200), y);
    return Array.from({ length: 1 + random(2) }, () =>
      picture((id += 1), {
        wrap: (['square', 'square', 'topAndBottom', 'none'] as const)[random(4)]!,
        x: share(25) ? 'inside' : share(33) ? 'outside' : random(200),
        y: y + random(20),
        width: 30 + random(8) * 15,
        height: 10 + random(5) * 12,
      })
    ).join('');
  };
  const furniture = made.options.sectionFurniture!.map((own, section): PageFurniture => {
    const stories = (kind: 'hdr' | 'ftr') =>
      new Map(
        [...(kind === 'hdr' ? own.headers : own.footers)].map(([variant, plain]) => [
          variant,
          share(65) ? story(kind, `${section}${variant}`, objects(kind), 200) : plain,
        ])
      );
    return { ...own, headers: stories('hdr'), footers: stories('ftr') };
  });
  return { ...made, options: { ...made.options, sectionFurniture: furniture } };
}
