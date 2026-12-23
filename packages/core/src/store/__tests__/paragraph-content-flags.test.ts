import { expect, test } from 'bun:test';
import { readOoxmlPart, WML_NAMESPACE_URI, type OoxmlElement } from '../package/ooxml-tree.ts';
import {
  BOOKMARK,
  carryParagraphFlags,
  COMMENT,
  FORMAT_CHANGE,
  holdsNone,
  NAMESPACE,
  NOTE,
  RETIRED,
  REVISION,
  BREAK,
  CONTROL,
  DRAWING,
  DESCENDANT_ID,
  MOVE_NODE,
  MOVE_START,
  FIELD,
  LINK,
  NESTED_PARAGRAPH,
  paragraphContentFlags,
  RUBY,
  SYMBOL,
} from '../package/paragraph-content-flags.ts';
import { isPotentialRevisionElement } from '../store/revision-site-candidates.ts';
import { CELL_REVISION_NAMES } from '../store/revision-table-plan.ts';
import { REVISION_PROPERTY_CONTAINERS } from '../store/revision-property-records.ts';

const ALL_SCANS =
  FIELD |
  BOOKMARK |
  LINK |
  DRAWING |
  NESTED_PARAGRAPH |
  DESCENDANT_ID |
  MOVE_START |
  MOVE_NODE |
  CONTROL |
  BREAK |
  SYMBOL |
  NOTE |
  FORMAT_CHANGE |
  COMMENT |
  REVISION |
  NAMESPACE |
  RETIRED |
  RUBY;

function paragraph(inner: string): OoxmlElement {
  const result = readOoxmlPart(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}" xmlns:x="urn:other"><w:body><w:p>${inner}</w:p></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!result.ok) throw new Error('Invalid fixture');
  const body = result.part.root.children[0];
  const p = body?.kind === 'body' && body.children[0];
  if (!p || p.kind !== 'paragraph') throw new Error('Missing paragraph');
  return p;
}

test('only a paragraph with no relevant descendants can skip all scans', () => {
  const plain = paragraph('<w:pPr/><w:r><w:t>plain text</w:t></w:r>');
  expect(paragraphContentFlags(plain)).toBe(0);
  expect(paragraphContentFlags(plain.children[1]!)).toBe(ALL_SCANS);
  expect(paragraphContentFlags(paragraph('<w:hyperlink w:anchor="here"/>')) & LINK).toBe(LINK);
  expect(paragraphContentFlags(paragraph('<w:bookmarkStart w:name="here" w:id="1"/>'))).toBe(
    BOOKMARK | DESCENDANT_ID
  );
  expect(paragraphContentFlags(paragraph('<w:r><w:fldChar w:fldCharType="end"/></w:r>'))).toBe(
    FIELD
  );
});

// A w:br (CT_Br, §17.3.3.1) can also occur in the result of a
// w:fldSimple (CT_SimpleField, §17.16.19).
test('the break scan includes breaks inside field results', () => {
  const pageBreak = '<w:r><w:br w:type="page"/></w:r>';
  expect(paragraphContentFlags(paragraph(pageBreak))).toBe(BREAK);
  const field = paragraph('<w:fldSimple w:instr="PAGE">' + pageBreak + '</w:fldSimple>');
  expect(paragraphContentFlags(field)).toBe(FIELD | BREAK);
});

test('nested stories, alternate content, and unknown wrappers leave the full scans enabled', () => {
  const outer = paragraph(
    '<w:r><w:pict><w:txbxContent><w:p><w:pPr/><w:fldSimple w:instr="PAGE"/></w:p></w:txbxContent></w:pict></w:r>'
  );
  expect(paragraphContentFlags(outer)).toBe(DRAWING | NESTED_PARAGRAPH | FIELD);
  const alternate = paragraph('<w:r><x:AlternateContent><x:fldChar/></x:AlternateContent></w:r>');
  expect(paragraphContentFlags(alternate)).toBe(DRAWING | FIELD);
  for (const element of ['drawing', 'object', 'pict']) {
    expect(paragraphContentFlags(paragraph(`<w:r><w:${element}/></w:r>`)) & DRAWING).toBe(DRAWING);
  }
});

test('the scan budget cannot turn a late marker into a negative result', () => {
  const long = paragraph('<w:r/>'.repeat(4096) + '<w:fldSimple w:instr="PAGE"/>');
  expect(paragraphContentFlags(long)).toBe(ALL_SCANS);
});

test('a nested revision or move keeps the corresponding review scan', () => {
  const nested = paragraph('<w:ins w:author="A" w:id="7"><w:r><w:t>text</w:t></w:r></w:ins>');
  expect(paragraphContentFlags(nested) & DESCENDANT_ID).toBe(DESCENDANT_ID);
  const moved = paragraph(
    '<w:moveFromRangeStart w:id="1" w:author="A" w:name="test" w:date="2022-01-01T00:00:00Z"/>'
  );
  expect(paragraphContentFlags(moved) & MOVE_START).toBe(MOVE_START);
  expect(paragraphContentFlags(moved) & MOVE_NODE).toBe(MOVE_NODE);
});

test('a move wrapper or end without a start still needs the move scan', () => {
  for (const kind of ['moveFrom', 'moveTo', 'moveFromRangeEnd', 'moveToRangeEnd']) {
    const node = paragraph(`<w:${kind} w:id="7" w:author="A"/>`);
    const flags = paragraphContentFlags(node);
    expect(flags & MOVE_NODE).toBe(MOVE_NODE);
    expect(flags & MOVE_START).toBe(0);
  }
});

test('the control scan covers typed wrappers, hidden controls and generic local names', () => {
  for (const body of [
    '<w:sdt><w:sdtContent><w:r><w:t>wrapped</w:t></w:r></w:sdtContent></w:sdt>',
    '<w:r><w:rPr><w:vanish/></w:rPr><w:sdt/></w:r>',
    '<x:sdt/>',
  ])
    expect(paragraphContentFlags(paragraph(body)) & CONTROL).toBe(CONTROL);
});

// w:sym (CT_Sym, ECMA-376 Part 1 §17.3.3.30) names a face apart from w:rFonts, so the font
// catalog walks only the paragraphs that hold one.
test('a symbol character anywhere in the paragraph sets the symbol flag', () => {
  expect(paragraphContentFlags(paragraph('<w:r><w:t>plain</w:t></w:r>')) & SYMBOL).toBe(0);
  for (const body of [
    '<w:r><w:sym w:font="Wingdings" w:char="F04A"/></w:r>',
    '<w:r><w:rPr><w:vanish/></w:rPr><w:sym w:font="Wingdings" w:char="F04A"/></w:r>',
    '<w:del w:id="1" w:author="A"><w:r><w:sym w:font="Wingdings" w:char="F04A"/></w:r></w:del>',
    '<x:wrap><x:sym/></x:wrap>',
  ])
    expect(paragraphContentFlags(paragraph(body)) & SYMBOL).toBe(SYMBOL);
});

// w:txbxContent (CT_TxbxContent, §20.4.2.38) is a nested story even before it holds a w:p.
test('a text box content with no paragraph still counts as a nested story', () => {
  const empty = paragraph('<w:r><x:wrap><w:txbxContent/></x:wrap><w:t>odd</w:t></w:r>');
  expect(paragraphContentFlags(empty) & NESTED_PARAGRAPH).toBe(NESTED_PARAGRAPH);
});

test('every element that can record a revision has the revision flag', () => {
  const names = [
    ...CELL_REVISION_NAMES,
    ...REVISION_PROPERTY_CONTAINERS.keys(),
    ...['ins', 'del', 'moveFrom', 'moveTo', 'moveFromRangeStart', 'moveToRangeStart'],
    'numberingChange',
  ];
  for (const name of names) {
    const holder = paragraph(`<w:r><w:rPr><w:${name}/></w:rPr></w:r>`);
    const [run] = holder.children;
    const element = run!.kind !== 'textValue' && run!.children[0];
    const record = element && element.kind !== 'textValue' && element.children[0];
    if (!record) throw new Error(`Missing ${name}`);
    expect([name, isPotentialRevisionElement(record)]).toEqual([name, true]);
    expect([name, paragraphContentFlags(holder) & REVISION]).toEqual([name, REVISION]);
  }
});

test('comment marks, bound prefixes and retired paragraphs are told apart from plain text', () => {
  for (const mark of [
    '<w:commentRangeStart w:id="1"/>',
    '<w:commentRangeEnd w:id="1"/>',
    '<w:r><w:commentReference w:id="1"/></w:r>',
  ])
    expect(paragraphContentFlags(paragraph(mark)) & COMMENT).toBe(COMMENT);
  expect(paragraphContentFlags(paragraph('<w:r xmlns:y="urn:y"><w:t>a</w:t></w:r>'))).toBe(
    NAMESPACE
  );
  const marker = { ...paragraph('<w:r/>').children[0]!, localName: 'retired', children: [] };
  const retired = { ...paragraph('<w:r/>'), children: [marker] } as OoxmlElement;
  expect(paragraphContentFlags(retired) & RETIRED).toBe(RETIRED);
});

test('a copy takes over the flags only with the same children', () => {
  const field = paragraph('<w:fldSimple w:instr="PAGE"/>');
  expect(paragraphContentFlags(field)).toBe(FIELD);
  const copy = { ...field, attributes: [] } as OoxmlElement;
  carryParagraphFlags(field, copy);
  expect(paragraphContentFlags(copy)).toBe(FIELD);
  const other = { ...field, children: [] } as OoxmlElement;
  carryParagraphFlags(field, other);
  expect(paragraphContentFlags(other)).toBe(0);
});

function firstTable(rows: string): OoxmlElement {
  const result = readOoxmlPart(
    `<w:document xmlns:w="${WML_NAMESPACE_URI}"><w:body><w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid>${rows}</w:tbl></w:body></w:document>`,
    { name: '/word/document.xml', contentType: 'application/xml' }
  );
  if (!result.ok) throw new Error('Invalid fixture');
  const body = result.part.root.children[0];
  const table = body?.kind === 'body' && body.children[0];
  if (!table || table.kind !== 'table') throw new Error('Missing table');
  return table;
}

test('a table row answers for its properties, its cells, and tables inside them', () => {
  const cell = (inner: string) => `<w:tc><w:tcPr/>${inner}<w:p/></w:tc>`;
  const nested = (inner: string) =>
    `<w:tbl><w:tblPr/><w:tblGrid><w:gridCol/></w:tblGrid><w:tr>${cell(inner)}</w:tr></w:tbl>`;
  const control = '<w:sdt><w:sdtContent><w:p/></w:sdtContent></w:sdt>';
  const rowOf = (row: string) => firstTable(row).children.find(({ kind }) => kind === 'tableRow')!;
  const every = [COMMENT, REVISION, CONTROL, NOTE, DRAWING, FIELD];
  const found = (row: string) => every.filter((flag) => !holdsNone(rowOf(row), flag));
  expect(found(`<w:tr>${cell('<w:p><w:r><w:t>a</w:t></w:r></w:p>')}</w:tr>`)).toEqual([]);
  expect(found(`<w:tr><w:trPr><w:ins w:id="1"/></w:trPr>${cell('')}</w:tr>`)).toEqual([REVISION]);
  expect(found(`<w:tr><w:tc><w:tcPr><w:cellIns w:id="1"/></w:tcPr><w:p/></w:tc></w:tr>`)).toEqual([
    REVISION,
  ]);
  expect(found(`<w:tr>${cell('<w:commentRangeStart w:id="1"/>')}</w:tr>`)).toEqual([COMMENT]);
  for (const wrap of [(inner: string) => inner, nested, (inner: string) => nested(nested(inner))]) {
    expect(found(`<w:tr>${cell(wrap(control))}</w:tr>`)).toEqual([CONTROL]);
    const note = '<w:p><w:r><w:footnoteReference w:id="2"/></w:r></w:p>';
    expect(found(`<w:tr>${cell(wrap(note))}</w:tr>`)).toEqual([NOTE]);
    expect(found(`<w:tr>${cell(wrap('<w:p><w:r><w:drawing/></w:r></w:p>'))}</w:tr>`)).toEqual([
      DRAWING,
    ]);
  }
  // Every other element has to be read by the walk itself.
  expect(holdsNone(firstTable(`<w:tr>${cell('')}</w:tr>`), COMMENT)).toBe(false);
});
