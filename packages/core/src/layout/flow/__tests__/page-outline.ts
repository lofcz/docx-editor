// What a stored page holds of a page record: where everything stands, and what is drawn around it.

import type {
  BlockFragmentRecord,
  LayoutBox,
  NoteAreaRecord,
  PageRecord,
  SemanticLayout,
} from '../../semantic-records.ts';

const boxOf = ({ x, y, width, height }: LayoutBox) => [x, y, width, height];
/** `/word/document.xml#0.0.3` is `0.0.3`. */
const nameOf = (id: string): string => id.replace(/^.*#(?=[\d.]+$)/, '');

function blockOf(block: BlockFragmentRecord): unknown {
  if (block.kind === 'table')
    return {
      table: nameOf(block.id.replace(/#f\d+$/, '')),
      goesOn: block.fragmentIndex > 0,
      box: boxOf(block.box),
      rows: block.rows.map((row) => ({
        box: boxOf(row.box),
        ...(row.isHeaderRepeat ? { repeats: true } : {}),
        cells: row.cells.map((cell) => [boxOf(cell.box), cell.blocks.map(blockOf)]),
      })),
    };
  const { range, spacing, borders, bottomBorder, shadingBox, outOfFlow } = block;
  return {
    text: nameOf(block.paragraphId),
    goesOn: block.fragmentIndex > 0,
    ends: block.paragraphEnd === true,
    range: [range.start, range.end],
    space: [spacing.before, spacing.after],
    box: boxOf(block.box),
    lines: block.lines.map((line) => [
      line.range.start,
      line.range.end,
      line.box.y,
      line.box.height,
      line.spans[0]?.box.x,
    ]),
    ...(borders ? { borders } : {}),
    ...(bottomBorder ? { bottomBorder } : {}),
    ...(shadingBox ? { shading: boxOf(shadingBox) } : {}),
    ...(outOfFlow ? { outOfFlow } : {}),
  };
}

const textIn = (blocks: readonly BlockFragmentRecord[]): string =>
  blocks
    .map((block) =>
      block.kind === 'table'
        ? block.rows.map(({ cells }) => cells.map((cell) => textIn(cell.blocks)).join('|')).join()
        : block.lines.map(({ spans }) => spans.map(({ text }) => text).join('')).join('/')
    )
    .join('¶');

const notesOf = (area: NoteAreaRecord | undefined) =>
  area && {
    box: boxOf(area.box),
    notes: area.notes.map((note) => [note.scopeId, note.mark, boxOf(note.box)]),
  };

function outlineOf(page: PageRecord): unknown {
  const { header, footer, footnotes, endnotes, columnSeparators, pageFieldSource } = page;
  return {
    box: boxOf(page.box),
    room: boxOf(page.contentBox),
    ...(page.parityBlank ? { blank: true } : {}),
    ...(pageFieldSource
      ? { number: [pageFieldSource.pageNumber, pageFieldSource.sectionPageCount] }
      : {}),
    blocks: page.fragments.map(blockOf),
    ...(header ? { header: [boxOf(header.box), textIn(header.fragments)] } : {}),
    ...(footer ? { footer: [boxOf(footer.box), textIn(footer.fragments)] } : {}),
    ...(footnotes ? { footnotes: notesOf(footnotes) } : {}),
    ...(endnotes ? { endnotes: notesOf(endnotes) } : {}),
    ...(columnSeparators ? { separators: columnSeparators.map(boxOf) } : {}),
  };
}

export const pageOutline = ({ pages }: SemanticLayout): unknown => pages.map(outlineOf);
