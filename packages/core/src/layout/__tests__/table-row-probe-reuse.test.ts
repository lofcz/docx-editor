import { createParagraphLayoutCache, layoutNodeTokenVisitTestRecorder } from '../layout-cache.ts';
import { applyTreeOp } from '../../store/index.ts';
import { revisionAuthorFilter } from '../revision-projection.ts';
import { createLayoutSession } from '../layout-session.ts';
import { expect, test } from 'bun:test';
import type { OoxmlElement } from '@docx-editor.dev/core/store';
import { squareWrapZone } from './float-over-table-harness.ts';
import { createRowProbeReuse } from '../table-row-probe-reuse.ts';
import {
  initialCellCursors,
  layoutRowFragmentBounded,
  layoutRowFragment,
  type TableFlowDeps,
} from '../semantic-table-layout.ts';
import { readTableStructure } from '../semantic-table.ts';
import { lay, load, row, table, para, measurer, styleCascade } from './table-row-keep-fixtures.ts';

function fixture(xml = row('text', { first: para('first', 3) + para('second', 2) })) {
  const part = load(table([xml]));
  const node = part.root.children
    .find((n) => n.kind === 'body')!
    .children.find((n) => n.kind === 'table')! as OoxmlElement;
  return readTableStructure(node, 310, 0, styleCascade)!;
}
function deps(): TableFlowDeps {
  let n = 0;
  return {
    measurer,
    styleCascade,
    producer: 'test',
    nextLineId: (id, start, index) => `${id}:${start}:${index}:${n++}`,
  };
}

test('one-line cells keep exact line ids, break keys, and page cuts across repeated probes', () => {
  const structure = fixture(
    row('label', {
      first:
        '<w:p><w:pPr><w:jc w:val="right"/><w:spacing w:before="18" w:after="36"/></w:pPr></w:p>',
    })
  );
  const source = structure.rows[0]!;
  const cache: TableFlowDeps['cache'] = createParagraphLayoutCache();
  const place = (
    top: number,
    height: number,
    warm: boolean,
    extra: Partial<TableFlowDeps> = {}
  ) => {
    let ids = 0;
    const d: TableFlowDeps = {
      ...deps(),
      ...extra,
      cache: warm ? cache : createParagraphLayoutCache(),
      nextLineId: () => String(ids++),
    };
    const placed = layoutRowFragmentBounded(
      source,
      structure.columnWidthsPt,
      0.25,
      top,
      top + height,
      false,
      false,
      0,
      d,
      initialCellCursors(source)
    );
    return { placed, ids };
  };
  const initial = place(0, 80, true);
  const again = place(0, 80, true);
  expect(again).toEqual(initial);
  expect(again.placed.record.cells[0]!.blocks[0]).toBe(initial.placed.record.cells[0]!.blocks[0]);
  expect(again.ids).toBe(2);
  for (const height of [80, 14, 1]) {
    const at = 37.123456789;
    expect(place(at, height, true)).toEqual(place(at, height, false));
  }
  for (const extra of [
    { defaultTabStopPt: 60 },
    { projectionTokenForParagraph: () => 'updated' },
    { producer: 'changed' },
  ]) {
    expect(place(0, 80, true, extra)).toEqual(place(0, 80, false, extra));
  }
  cache.clear();
  expect(place(0, 80, true)).toEqual(initial);
});

test('a complete row with no cache builds no paragraph digests', () => {
  const structure = fixture();
  const recorder = layoutNodeTokenVisitTestRecorder();
  try {
    layoutRowFragment(structure.rows[0]!, structure.columnWidthsPt, 0, 0, false, 0, deps());
    expect(recorder.nodeVisits).toBe(0);
  } finally {
    recorder.dispose();
  }
});

for (const top of [0, 14.123456789, 83.33333333333333]) {
  test(`reused row has exact placement and line identities at ${top}`, () => {
    const s = fixture();
    const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const d = deps();
    p.measure(s.rows[0]!, 2.3456789, top, d);
    const actual = p.take(s.rows[0]!, 2.3456789, top, { ...d, rowAtPageStart: false });
    expect(actual).not.toBeNull();
    expect(actual).toEqual(
      layoutRowFragment(
        s.rows[0]!,
        s.columnWidthsPt,
        2.3456789,
        top,
        false,
        0,
        deps(),
        s.cellSpacingPt
      )
    );
    expect(p.take(s.rows[0]!, 2.3456789, top, d)).toBeNull();
  });
}

test('placement reuses only the same page position and immutable row inputs', () => {
  const s = fixture(row('plain'));
  const source = s.rows[0]!;
  const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const d = deps();
  const inside = probe.placementDeps(d, false);
  expect(inside.rowAtPageStart).toBe(false);
  expect(d.rowAtPageStart).toBeUndefined();
  expect(probe.placementDeps(d, false)).toBe(inside);
  probe.measure(source, 0, 0, d);
  expect(probe.take(source, 0, 0, inside)).not.toBeNull();
  probe.measure(source, 0, 0, d);
  expect(probe.take(source, 0, 0, probe.placementDeps(d, true))).toBeNull();
  probe.measure(source, 0, 0, d);
  const changed = probe.placementDeps({ ...d, defaultTabStopPt: 90 }, false);
  expect(probe.take(source, 0, 0, changed)).toBeNull();
  expect(probe.placementDeps(inside, false)).toBe(inside);
});

test('a measured inline row keeps the exact wrap zones of its page', () => {
  const s = fixture();
  const source = s.rows[0]!;
  const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const zone = squareWrapZone({
    anchorParagraphId: 'earlier',
    top: 0,
    left: 0,
    height: 95,
    width: 65,
    contentWidth: 310,
  });
  let zones: readonly (typeof zone)[] = [zone];
  const d = { ...deps(), pageExclusionZones: () => zones };
  probe.measure(source, 0, 0, d);
  const placed = probe.take(source, 0, 0, d);
  const fresh = layoutRowFragment(
    source,
    s.columnWidthsPt,
    0,
    0,
    false,
    0,
    { ...deps(), pageExclusionZones: () => zones },
    s.cellSpacingPt
  );
  expect(placed).toEqual(fresh);
  expect(placed).not.toEqual(
    layoutRowFragment(source, s.columnWidthsPt, 0, 0, false, 0, deps(), s.cellSpacingPt)
  );
  probe.measure(source, 0, 0, d);
  zones = [zone];
  expect(probe.take(source, 0, 0, d)).toBeNull();
  probe.measure(source, 0, 0, d);
  zones = [];
  expect(probe.take(source, 0, 0, d)).toBeNull();
});

test('changed geometry, inputs, and page admission invalidate a probe', () => {
  const s = fixture();
  const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const d = deps();
  for (const change of [
    { defaultTabStopPt: 80 },
    { rowAtPageStart: true },
    { producer: 'other' },
    { pageExclusionZones: () => [{}] },
  ]) {
    p.measure(s.rows[0]!, 0, 0, d);
    expect(p.take(s.rows[0]!, 0, 0, { ...d, ...change } as TableFlowDeps)).toBeNull();
  }
  p.measure(s.rows[0]!, 0, 0, d);
  expect(p.take(s.rows[0]!, 0, 0.001, d)).toBeNull();
  p.measure(s.rows[0]!, 0, 0, d);
  expect(p.take(s.rows[0]!, 1, 0, d)).toBeNull();
});

for (const xml of [
  row('header', { header: true }),
  row('nested', { first: table([row('inside')]) }),
  row('field', {
    first: '<w:p><w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple></w:p>',
  }),
]) {
  test('complex row keeps the regular placement path', () => {
    const s = fixture(xml);
    const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const d = deps();
    p.measure(s.rows[0]!, 0, 0, d);
    expect(p.take(s.rows[0]!, 0, 0, d)).toBeNull();
  });
}

for (const code of ['FORMTEXT', 'FORMCHECKBOX', 'FORMDROPDOWN']) {
  test(`a ${code} row uses its measurement once and keeps the complete field`, () => {
    const first =
      '<w:p><w:pPr><w:suppressAutoHyphens/></w:pPr>' +
      '<w:r><w:fldChar w:fldCharType="begin"><w:ffData><w:name w:val="Test"/>' +
      '<w:enabled/><w:calcOnExit w:val="0"/></w:ffData></w:fldChar></w:r>' +
      `<w:r><w:instrText> ${code} </w:instrText></w:r>` +
      '<w:r><w:fldChar w:fldCharType="separate"/></w:r><w:r><w:t>AAA</w:t></w:r>' +
      '<w:r><w:fldChar w:fldCharType="end"/></w:r></w:p>';
    const s = fixture(row('form', { first }));
    const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const source = s.rows[0]!;
    const d = deps();
    probe.measure(source, 2.25, 7.5, d);
    const placed = probe.take(source, 2.25, 7.5, d);
    expect(placed).toEqual(
      layoutRowFragment(source, s.columnWidthsPt, 2.25, 7.5, false, 0, deps(), s.cellSpacingPt)
    );
    expect(probe.take(source, 2.25, 7.5, d)).toBeNull();
    probe.measure(source, 2.25, 7.5, d);
    expect(probe.take(source, 2.25, 7.5, { ...d, showFieldCodes: true })).toBeNull();
  });
}

test('semantic merge continuations and vertical text cannot reuse probes', () => {
  const s = fixture();
  for (const change of [{ vMergeContinue: true }, { textDirection: 'btLr' as const }]) {
    const r = { ...s.rows[0]!, cells: s.rows[0]!.cells.map((c) => ({ ...c, ...change })) };
    const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const d = deps();
    p.measure(r, 0, 0, d);
    expect(p.take(r, 0, 0, d)).toBeNull();
  }
});

test('probe dependency comparison handles removed, undefined, and inherited keys', () => {
  const s = fixture();
  const source = s.rows[0]!;
  const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const base = deps();
  probe.measure(source, 0, 0, { ...base, defaultTabStopPt: 80 });
  expect(probe.take(source, 0, 0, base)).toBeNull();
  probe.measure(source, 0, 0, { ...base, defaultTabStopPt: undefined });
  expect(probe.take(source, 0, 0, base)).not.toBeNull();
  const inherited = Object.assign(Object.create({ unrelated: 'ignored' }), base) as TableFlowDeps;
  probe.measure(source, 0, 0, base);
  expect(probe.take(source, 0, 0, inherited)).not.toBeNull();
});

test('proofing anchors and optional hyphens keep the same line ranges in the reused row', () => {
  const first =
    '<w:p><w:proofErr w:type="spellStart"/>' +
    '<w:r><w:t>doc</w:t><w:softHyphen/><w:t>ument</w:t></w:r>' +
    '<w:proofErr w:type="spellEnd"/></w:p>';
  const s = fixture(row('proof', { first }));
  const source = s.rows[0]!;
  const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const d = deps();
  probe.measure(source, 2.25, 7.5, d);
  expect(probe.take(source, 2.25, 7.5, d)).toEqual(
    layoutRowFragment(source, s.columnWidthsPt, 2.25, 7.5, false, 0, deps(), s.cellSpacingPt)
  );
});

test('a nested table that splits after editing retains the lines of a fresh layout', () => {
  const rows = Array.from({ length: 26 }, (_, i) => row('N' + i, { lines: i === 7 ? 2 : 1 }));
  const nested = table(rows).replaceAll('3000', '1500').replace('6000', '3000');
  let part = load(table([row('H'), row('M', { first: nested + '<w:p/>' }), row('T')]));
  const outer = part.root.children
    .find((n) => n.kind === 'body')!
    .children.find((n) => n.kind === 'table')! as OoxmlElement;
  const inner = readTableStructure(outer, 310, 0, styleCascade)!.rows[1]!.cells[0]!
    .blocks[0]! as OoxmlElement;
  const structure = readTableStructure(inner, 150, 1, styleCascade)!;
  const options = { session: createLayoutSession(), cache: createParagraphLayoutCache() };
  const original = part;
  const initial = lay(original, 15, options);
  expect(initial.pages.length).toBeGreaterThan(2);
  for (const [index, text] of [
    [7, 'X'],
    [7, 'abcd'],
    [18, 'ŷ'],
    [7, 'wide words '.repeat(10)],
    [23, 'E'],
  ] as const) {
    const paragraphId = structure.rows[index]!.cells[0]!.blocks[0]!.id;
    const edit = applyTreeOp(part, { op: 'insertText', paragraphId, offset: 1, text });
    if (!edit.ok) throw Error(edit.reason);
    part = edit.part;
    expect(lay(part, 15, options).pages).toEqual(lay(part).pages);
  }
  expect(lay(original, 15, options).pages).toEqual(initial.pages);
});

const tracked = (kind: 'ins' | 'del') =>
  `<w:${kind} w:id="7" w:author="Reviewer" w:date="2020-01-01T00:00:00Z">`;

test('a row with tracked run content places its measured probe once, exactly', () => {
  const first =
    '<w:p><w:r><w:t xml:space="preserve">Keep </w:t></w:r>' +
    tracked('del') +
    '<w:r><w:delText xml:space="preserve">old words </w:delText></w:r></w:del>' +
    tracked('ins') +
    '<w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">new words that wrap in the cell </w:t></w:r></w:ins>' +
    '<w:r><w:t>tail</w:t></w:r></w:p>';
  const s = fixture(row('tracked', { first }));
  const source = s.rows[0]!;
  for (const displayMode of ['all-markup', 'proposed', 'original'] as const) {
    const probe = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const d = { ...deps(), displayMode };
    probe.measure(source, 2.25, 7.5, d);
    expect(probe.take(source, 2.25, 7.5, d)).toEqual(
      layoutRowFragment(
        source,
        s.columnWidthsPt,
        2.25,
        7.5,
        false,
        0,
        { ...deps(), displayMode },
        s.cellSpacingPt
      )
    );
    probe.measure(source, 2.25, 7.5, d);
    const other = displayMode === 'original' ? 'proposed' : 'original';
    expect(probe.take(source, 2.25, 7.5, { ...d, displayMode: other })).toBeNull();
  }
});

for (const [name, first] of [
  [
    'a field in an insertion',
    '<w:p>' + tracked('ins') + '<w:r><w:fldChar w:fldCharType="begin"/></w:r></w:ins></w:p>',
  ],
  ['plain text in a deletion', '<w:p>' + tracked('del') + '<w:r><w:t>x</w:t></w:r></w:del></w:p>'],
  ['deleted text outside a deletion', '<w:p><w:r><w:delText>x</w:delText></w:r></w:p>'],
  [
    'a hyperlink in an insertion',
    '<w:p>' +
      tracked('ins') +
      '<w:hyperlink w:anchor="a"><w:r><w:t>x</w:t></w:r></w:hyperlink></w:ins></w:p>',
  ],
] as const) {
  test(`${name} keeps the regular placement path`, () => {
    const s = fixture(row('tracked', { first }));
    const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
    const d = deps();
    p.measure(s.rows[0]!, 0, 0, d);
    expect(p.take(s.rows[0]!, 0, 0, d)).toBeNull();
  });
}

test('a split tracked row keeps fresh placement across author filters and a new hyperlink', () => {
  // w:ins (CT_RunTrackChange, §17.13.5.18) inside a w:tc (CT_Tc, §17.4.65).
  const first =
    '<w:p><w:r><w:t>Link</w:t></w:r>' +
    tracked('ins') +
    '<w:r><w:t>inserted words</w:t></w:r></w:ins></w:p>' +
    para('long', 25);
  const original = load(table([row('first'), row('middle', { first }), row('last')]));
  const readRows = (part: typeof original) => {
    const node = part.root.children
      .find((n) => n.kind === 'body')!
      .children.find((n) => n.kind === 'table')! as OoxmlElement;
    return readTableStructure(node, 310, 0, styleCascade)!;
  };
  const structure = readRows(original);
  const probe = createRowProbeReuse(structure.columnWidthsPt, structure.cellSpacingPt);
  const take = (tablePart: typeof original) => {
    const source = readRows(tablePart).rows[1]!;
    const dependency = deps();
    probe.measure(source, 0, 0, dependency);
    return probe.take(source, 0, 0, dependency);
  };
  expect(take(original)).not.toBeNull();
  const options = { session: createLayoutSession(), cache: createParagraphLayoutCache() };
  const initial = lay(original, 15, options);
  expect(
    initial.pages.some((page) =>
      page.fragments.some(
        (fragment) =>
          fragment.kind === 'table' &&
          fragment.rows.some((item) => item.rowIndex === 1 && item.isContinuation)
      )
    )
  ).toBe(true);
  // A w:hyperlink (CT_Hyperlink, §17.16.22) makes the text-only probe ineligible.
  const paragraphId = structure.rows[1]!.cells[0]!.blocks[0]!.id;
  const edit = applyTreeOp(original, {
    op: 'insertHyperlink',
    paragraphId,
    start: 0,
    end: 4,
    anchor: 'target',
  });
  if (!edit.ok) throw Error(edit.reason);
  expect(take(edit.part)).toBeNull();
  for (const displayMode of ['all-markup', 'proposed', 'original'] as const) {
    for (const authors of [['Reviewer'], ['Other']]) {
      const view = { displayMode, revisionAuthorFilter: revisionAuthorFilter(authors) };
      for (const part of [original, edit.part, original]) {
        expect(lay(part, 15, { ...options, ...view }).pages).toEqual(lay(part, 15, view).pages);
      }
    }
  }
});

test('plain inline controls share one placement and keep their content ranges and line ids', () => {
  const content =
    '<w:sdtPr><w:tag w:val="atom"/><w:id w:val="4"/><w:lock w:val="sdtContentLocked"/></w:sdtPr>';
  const cell = (text: string) =>
    '<w:p><w:sdt>' + content + '<w:sdtContent>' + text + '</w:sdtContent></w:sdt></w:p>';
  const s = fixture(row('control', { first: cell('<w:r><w:t>Equation</w:t></w:r>') }));
  const p = createRowProbeReuse(s.columnWidthsPt, s.cellSpacingPt);
  const d = deps(),
    source = s.rows[0]!;
  p.measure(source, 0, 25, d);
  const result = p.take(source, 0, 25, d);
  expect(result).not.toBeNull();
  expect(result).toEqual(
    layoutRowFragment(source, s.columnWidthsPt, 0, 25, false, 0, deps(), s.cellSpacingPt)
  );
  for (const special of [
    cell('<w:fldSimple w:instr="PAGE"><w:r><w:t>1</w:t></w:r></w:fldSimple>'),
    cell('<w:r><w:drawing/></w:r>'),
    cell('<w:r><w:t>Placeholder</w:t></w:r>').replace('<w:id', '<w:showingPlcHdr/><w:id'),
  ]) {
    const other = fixture(row('special', { first: special }));
    const q = createRowProbeReuse(other.columnWidthsPt, other.cellSpacingPt);
    q.measure(other.rows[0]!, 0, 25, d);
    expect(q.take(other.rows[0]!, 0, 25, d)).toBeNull();
  }
});
