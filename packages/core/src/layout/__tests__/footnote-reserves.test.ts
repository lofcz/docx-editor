// Footnote bottom-reservation: body shrink, ref+note co-location, idempotent reflow.
import { GlobalRegistrator } from '@happy-dom/global-registrator';
if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

import { describe, expect, test } from 'bun:test';
import { unzipSync, zipSync, strToU8 } from 'fflate';
import { readOoxmlPackage } from '../../store/package/ooxml-package.ts';
import { resolveNotesPart } from '../../store/package/note-references.ts';
import { TreePackageStore } from '../../store/store/tree-package-store.ts';
import { normalizeParagraphIdentity } from '../../store/package/para-id.ts';
import {
  resolveEndnoteProperties,
  resolveFootnoteProperties,
} from '../../store/package/note-properties.ts';
import { createFixedMeasurer } from '../fixed-measurer.ts';
import { createLayoutSession, type LayoutSession } from '../layout-session.ts';
import { layoutSemanticDocument } from '../semantic-layout.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import type { PageRecord, SemanticLayout } from '../semantic-records.ts';

const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
const CT = 'http://schemas.openxmlformats.org/package/2006/content-types';
const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';

function bodyUsedHeight(page: PageRecord): number {
  let bottom = 0;
  for (const fragment of page.fragments) {
    bottom = Math.max(bottom, fragment.box.y + fragment.box.height);
  }
  return bottom;
}

/** Dense body so a page fills without footnote reservation; one ref + multi-line note. */
function filledPageWithFootnoteDoc(): Uint8Array {
  const bodyParas = Array.from({ length: 48 }, (_, i) => {
    const text = `Body line ${i} ${'word '.repeat(28)}`;
    if (i === 2) {
      return `<w:p><w:r><w:t>${text}</w:t><w:footnoteReference w:id="1"/></w:r></w:p>`;
    }
    return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
  }).join('');
  const noteParas = Array.from(
    { length: 6 },
    (_, i) => `<w:p><w:r><w:t>Footnote para ${i} ${'note '.repeat(20)}</w:t></w:r></w:p>`
  ).join('');
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
        bodyParas +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
        '</w:body></w:document>'
    ),
    'word/footnotes.xml': strToU8(
      `<w:footnotes xmlns:w="${W}">` +
        `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
        `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
        `<w:footnote w:id="1">${noteParas}</w:footnote>` +
        '</w:footnotes>'
    ),
  });
}

function loadNotesDoc(bytes: Uint8Array): {
  part: ReturnType<typeof readOoxmlPackage> extends { ok: true; package: infer P }
    ? P extends { parts: Map<string, infer Part> }
      ? Part
      : never
    : never;
  notes: NotesLayoutInput;
} {
  const loaded = readOoxmlPackage(bytes);
  expect(loaded.ok).toBe(true);
  if (!loaded.ok) throw new Error(loaded.reason);
  const part = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
  const documentFootnoteProps = resolveFootnoteProperties(undefined, undefined);
  const documentEndnoteProps = resolveEndnoteProperties(undefined, undefined);
  const notes: NotesLayoutInput = {
    footnotesPart: resolveNotesPart(loaded.package, 'footnote'),
    endnotesPart: null,
    footnotePropsBySection: [documentFootnoteProps],
    endnotePropsBySection: [documentEndnoteProps],
    documentFootnoteProps,
    documentEndnoteProps,
    measurer: createFixedMeasurer(),
    producer: 'footnote-reserves-test',
  };
  return { part, notes };
}

/** Small footnote body — enough for controlled mock reflow and reserve tests. */
function singleRefFootnoteDoc(withSecondRef = false): Uint8Array {
  return zipSync({
    '[Content_Types].xml': strToU8(
      `<Types xmlns="${CT}">` +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
        '</Types>'
    ),
    '_rels/.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
    ),
    'word/_rels/document.xml.rels': strToU8(
      `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
    ),
    'word/document.xml': strToU8(
      `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
        '<w:p><w:r><w:t>Body with footnote</w:t><w:footnoteReference w:id="1"/></w:r></w:p>' +
        (withSecondRef
          ? '<w:p><w:r><w:t>Second footnote</w:t><w:footnoteReference w:id="2"/></w:r></w:p>'
          : '') +
        '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
        '</w:body></w:document>'
    ),
    'word/footnotes.xml': strToU8(
      `<w:footnotes xmlns:w="${W}">` +
        `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
        `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
        `<w:footnote w:id="1"><w:p><w:r><w:t>Note ${'line '.repeat(12)}</w:t></w:r></w:p></w:footnote>` +
        (withSecondRef
          ? '<w:footnote w:id="2"><w:p><w:r><w:t>Section-end note</w:t></w:r></w:p></w:footnote>'
          : '') +
        '</w:footnotes>'
    ),
  });
}

describe('footnote bottom reservation', () => {
  test('reference and footnote share a page; body bottom is shortened', () => {
    const { part, notes } = loadNotesDoc(filledPageWithFootnoteDoc());
    const layout = layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      producer: 'footnote-reserves-test',
    });

    const host = layout.pages.find((page) =>
      (page.footnotes?.notes ?? []).some((n) => n.noteId === 1 && !n.continuation)
    );
    expect(host).toBeTruthy();
    const area = host!.footnotes!;
    expect(area.notes.some((n) => n.noteId === 1)).toBe(true);

    // Owning reference is on the same page (body fragment carries the footnote ref paragraph).
    const refParas = host!.fragments.filter((f) => f.kind === 'paragraph');
    expect(refParas.length).toBeGreaterThan(0);

    const used = bodyUsedHeight(host!);
    // Body ends at or above the footnote area — reservation shortened available body height.
    expect(used).toBeLessThanOrEqual(area.box.y - host!.contentBox.y + 0.5);
    expect(area.box.height).toBeGreaterThan(0);
    // Body does not consume the full content column once notes are reserved.
    expect(used + area.box.height).toBeLessThanOrEqual(host!.contentBox.height + 0.5);
    expect(used).toBeLessThan(host!.contentBox.height - area.box.height + 1);
  });

  test('the notes-pass memo reproduces a clean pass byte for byte', () => {
    const { part, notes } = loadNotesDoc(filledPageWithFootnoteDoc());
    const session = createLayoutSession();
    layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-memo-oracle',
    });
    // The editor rebuilds the notes input object every pass; a content-equal rebuild must
    // hit the session memo and still publish exactly what a memo-less pass publishes.
    const rebuiltNotes: NotesLayoutInput = { ...notes };
    const incremental = layoutSemanticDocument(part, 2, {
      measurer: notes.measurer,
      notes: rebuiltNotes,
      session,
      producer: 'notes-memo-oracle',
    });
    const clean = layoutSemanticDocument(part, 2, {
      measurer: notes.measurer,
      notes,
      producer: 'notes-memo-oracle',
    });
    expect(JSON.stringify(incremental)).toBe(JSON.stringify(clean));
  });
});

describe('incremental notes layout (reserve persistence)', () => {
  function multiPageFootnoteDoc(paragraphCount: number, footnoteEvery: number): Uint8Array {
    const bodyParas = Array.from({ length: paragraphCount }, (_, i) => {
      const text = `Body line ${i} ${'word '.repeat(18)}`;
      if (i > 0 && i % footnoteEvery === 0) {
        const id = Math.floor(i / footnoteEvery);
        return `<w:p><w:r><w:t>${text}</w:t><w:footnoteReference w:id="${id}"/></w:r></w:p>`;
      }
      return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    }).join('');
    const noteCount = Math.floor(paragraphCount / footnoteEvery);
    const notesXml = Array.from({ length: noteCount }, (_, i) => {
      const id = i + 1;
      return (
        `<w:footnote w:id="${id}">` +
        `<w:p><w:r><w:t>Note ${id} ${'note '.repeat(8)}</w:t></w:r></w:p>` +
        '</w:footnote>'
      );
    }).join('');
    return zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${CT}">` +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
          '</Types>'
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
          bodyParas +
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
          '</w:body></w:document>'
      ),
      'word/footnotes.xml': strToU8(
        `<w:footnotes xmlns:w="${W}">` +
          `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
          notesXml +
          '</w:footnotes>'
      ),
    });
  }

  function editedMultiPageFootnoteDoc(
    paragraphCount: number,
    footnoteEvery: number,
    editIndex: number
  ): Uint8Array {
    const bodyParas = Array.from({ length: paragraphCount }, (_, i) => {
      const text =
        i === editIndex
          ? `Body line ${i} EDITED ${'word '.repeat(18)}`
          : `Body line ${i} ${'word '.repeat(18)}`;
      if (i > 0 && i % footnoteEvery === 0) {
        const id = Math.floor(i / footnoteEvery);
        return `<w:p><w:r><w:t>${text}</w:t><w:footnoteReference w:id="${id}"/></w:r></w:p>`;
      }
      return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    }).join('');
    const noteCount = Math.floor(paragraphCount / footnoteEvery);
    const notesXml = Array.from({ length: noteCount }, (_, i) => {
      const id = i + 1;
      return (
        `<w:footnote w:id="${id}">` +
        `<w:p><w:r><w:t>Note ${id} ${'note '.repeat(8)}</w:t></w:r></w:p>` +
        '</w:footnote>'
      );
    }).join('');
    return zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${CT}">` +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
          '</Types>'
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
          bodyParas +
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
          '</w:body></w:document>'
      ),
      'word/footnotes.xml': strToU8(
        `<w:footnotes xmlns:w="${W}">` +
          `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:continuationSeparator/></w:r></w:p></w:footnote>` +
          notesXml +
          '</w:footnotes>'
      ),
    });
  }

  const layoutShape = (layout: SemanticLayout): string =>
    JSON.stringify(
      layout.pages.map((page) => ({
        index: page.index,
        box: page.box,
        contentBox: page.contentBox,
        fragments: page.fragments.map((f) => ({
          kind: f.kind,
          id: f.id,
          box: f.box,
          ...(f.kind === 'paragraph'
            ? { paragraphId: f.paragraphId, range: f.range, lines: f.lines.length }
            : {}),
        })),
        footnoteHeight: page.footnotes?.box.height ?? 0,
        footnoteNotes: (page.footnotes?.notes ?? []).map((n) => ({
          id: n.noteId,
          continuation: n.continuation,
        })),
      }))
    );

  test('a reference that comes or goes lays out the sheet below it again', () => {
    // The block with the reference keeps its height, so only the note tells the sheets apart.
    const lines = (count: number, from: number) =>
      Array.from(
        { length: count },
        (_, at) => `<w:p><w:r><w:t>Line ${from + at}</w:t></w:r></w:p>`
      ).join('');
    const block = (inTable: boolean, noted: boolean) => {
      const text = `<w:p><w:r><w:t>Block</w:t>${noted ? '<w:footnoteReference w:id="1"/>' : ''}</w:r></w:p>`;
      return inTable
        ? `<w:tbl><w:tblGrid><w:gridCol w:w="4000"/></w:tblGrid><w:tr><w:tc>${text}</w:tc></w:tr></w:tbl>`
        : text;
    };
    const base = singleRefFootnoteDoc();
    const document = (inTable: boolean, noted: boolean) => {
      const files = unzipSync(base);
      files['word/document.xml'] = strToU8(
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>${lines(5, 0)}` +
          block(inTable, noted) +
          lines(120, 5) +
          '<w:sectPr><w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/></w:sectPr>' +
          '</w:body></w:document>'
      );
      return loadNotesDoc(zipSync(files));
    };
    for (const inTable of [false, true]) {
      const session = createLayoutSession();
      const lay = (noted: boolean, revision: number, kept?: LayoutSession) => {
        const { part, notes } = document(inTable, noted);
        return layoutSemanticDocument(part, revision, {
          measurer: notes.measurer,
          notes,
          producer: 'notes-reference-comes-and-goes',
          ...(kept ? { session: kept } : {}),
        });
      };
      for (const [step, noted] of [false, true, false, true].entries()) {
        const kept = lay(noted, step + 1, session);
        expect(kept.pages).toEqual(lay(noted, step + 1).pages);
        expect(kept.pages[0]!.footnotes?.notes.length ?? 0).toBe(noted ? 1 : 0);
      }
    }
  });

  test('unchanged footnote document keeps every page', () => {
    const { part, notes } = loadNotesDoc(multiPageFootnoteDoc(120, 20));
    const session = createLayoutSession();
    const first = layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-incremental-unchanged',
    });
    expect(first.pages.length).toBeGreaterThan(1);

    const second = layoutSemanticDocument(part, 2, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-incremental-unchanged',
    });
    expect(layoutShape(second)).toBe(layoutShape(first));
    expect(session.stats.placed).toBe(0);
    expect(session.stats.reusedPages).toBe(first.pages.length);
  });

  test('mid-document edit with footnotes matches a clean layout', () => {
    const { part, notes } = loadNotesDoc(multiPageFootnoteDoc(120, 20));
    const session = createLayoutSession();
    layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-incremental-edit',
    });

    const { part: editedPart, notes: editedNotes } = loadNotesDoc(
      editedMultiPageFootnoteDoc(120, 20, 55)
    );
    const incremental = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      session,
      producer: 'notes-incremental-edit',
    });
    const clean = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      producer: 'notes-incremental-edit',
    });
    expect(layoutShape(incremental)).toBe(layoutShape(clean));
  });

  test('typing in a referencing paragraph keeps distant note areas by identity', () => {
    // A keystroke in a paragraph that carries a footnote reference only SHIFTS the
    // reference's atom offset. The notes memo must survive that (marks, per-page reserve
    // and attach caches), so every page far from the edit hands the painter the SAME
    // attached page object — re-laying all note stories per keystroke is the regression
    // this pins (issue #631).
    const bytes = multiPageFootnoteDoc(120, 20);
    const loaded = readOoxmlPackage(bytes);
    expect(loaded.ok).toBe(true);
    if (!loaded.ok) throw new Error(loaded.reason);
    const main = loaded.package.parts.get(loaded.package.mainDocumentPart)!;
    const normalized = normalizeParagraphIdentity(main);
    const store = new TreePackageStore(loaded.package, normalized);
    const bodyStore = store.bodyStore();
    const documentFootnoteProps = resolveFootnoteProperties(undefined, undefined);
    const documentEndnoteProps = resolveEndnoteProperties(undefined, undefined);
    const notes: NotesLayoutInput = {
      footnotesPart: resolveNotesPart(loaded.package, 'footnote'),
      endnotesPart: null,
      footnotePropsBySection: [documentFootnoteProps],
      endnotePropsBySection: [documentEndnoteProps],
      documentFootnoteProps,
      documentEndnoteProps,
      measurer: createFixedMeasurer(),
      producer: 'notes-keystroke-reuse',
    };
    const session = createLayoutSession();
    const layoutNow = (revision: number) =>
      layoutSemanticDocument(bodyStore.part, revision, {
        measurer: notes.measurer,
        notes,
        session,
        producer: 'notes-keystroke-reuse',
      });
    const before = layoutNow(1);
    layoutNow(2);

    // Paragraph 60 carries footnote 3 in this fixture (every 20th paragraph cites).
    const body = bodyStore.part.root.children?.[0];
    const refParagraph = (body?.children ?? []).filter((n) => n.kind === 'paragraph')[60]!;
    const applied = bodyStore.transact((ctx) =>
      ctx.apply({ op: 'insertText', paragraphId: refParagraph.id, offset: 1, text: 'x' })
    );
    expect(applied.ok).toBe(true);

    const after = layoutNow(3);
    const clean = layoutSemanticDocument(bodyStore.part, 3, {
      measurer: notes.measurer,
      notes,
      producer: 'notes-keystroke-reuse',
    });
    expect(layoutShape(after)).toBe(layoutShape(clean));

    // Every page except the edited one keeps its attached record — footnote area included —
    // by IDENTITY, which is what proves no note story on those pages was re-laid.
    let reusedWithNotes = 0;
    for (let i = 0; i < after.pages.length; i += 1) {
      const now = after.pages[i]!;
      const was = before.pages[i]!;
      if (now === was && now.footnotes !== undefined) reusedWithNotes += 1;
    }
    expect(reusedWithNotes).toBeGreaterThanOrEqual(after.pages.length - 3);
  });

  test('900-paragraph footnote document: a pass without an edit places nothing', () => {
    const { part, notes } = loadNotesDoc(multiPageFootnoteDoc(900, 40));
    const session = createLayoutSession();
    const cold = layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-900-bench',
    });
    expect(cold.pages.length).toBeGreaterThan(10);

    const warm = layoutSemanticDocument(part, 2, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-900-bench',
    });
    expect(warm.pages.length).toBe(cold.pages.length);
    expect(session.stats.placed).toBe(0);
    expect(session.stats.reusedPages).toBe(cold.pages.length);

    const sessionEdit = createLayoutSession();
    layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session: sessionEdit,
      producer: 'notes-900-edit',
    });
    const { part: editedPart, notes: editedNotes } = loadNotesDoc(
      editedMultiPageFootnoteDoc(900, 40, 450)
    );
    const incremental = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      session: sessionEdit,
      producer: 'notes-900-edit',
    });
    const clean = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      producer: 'notes-900-edit',
    });
    expect(layoutShape(incremental)).toBe(layoutShape(clean));
  });
});

describe('multi-section reserve locality', () => {
  /**
   * Section 0 spans three pages and carries the one citation on its LAST page (reserve page
   * slot 2). Sections 1 and 2 are one page each, so slot 2 sits past every reserve slot
   * their passes can read — a reserve there must not enter their context keys.
   */
  function multiSectionFootnoteDoc(noteWords: number): Uint8Array {
    const sectPr =
      '<w:pgSz w:w="12240" w:h="15840"/><w:pgMar w:top="720" w:right="720" w:bottom="720" w:left="720"/>';
    const section0 = Array.from({ length: 80 }, (_, i) => {
      const text = `S0 line ${i} ${'word '.repeat(18)}`;
      if (i === 75) {
        return `<w:p><w:r><w:t>${text}</w:t><w:footnoteReference w:id="1"/></w:r></w:p>`;
      }
      return `<w:p><w:r><w:t>${text}</w:t></w:r></w:p>`;
    }).join('');
    const shortSection = (label: string): string =>
      Array.from(
        { length: 4 },
        (_, i) => `<w:p><w:r><w:t>${label} line ${i} ${'word '.repeat(10)}</w:t></w:r></w:p>`
      ).join('');
    const sectionBreak = `<w:p><w:pPr><w:sectPr>${sectPr}</w:sectPr></w:pPr></w:p>`;
    return zipSync({
      '[Content_Types].xml': strToU8(
        `<Types xmlns="${CT}">` +
          '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
          '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
          '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/>' +
          '</Types>'
      ),
      '_rels/.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rId1" Type="${R}/officeDocument" Target="word/document.xml"/></Relationships>`
      ),
      'word/_rels/document.xml.rels': strToU8(
        `<Relationships xmlns="${REL}"><Relationship Id="rIdFn" Type="${R}/footnotes" Target="footnotes.xml"/></Relationships>`
      ),
      'word/document.xml': strToU8(
        `<w:document xmlns:w="${W}" xmlns:r="${R}"><w:body>` +
          section0 +
          sectionBreak +
          shortSection('S1') +
          sectionBreak +
          shortSection('S2') +
          `<w:sectPr>${sectPr}</w:sectPr>` +
          '</w:body></w:document>'
      ),
      'word/footnotes.xml': strToU8(
        `<w:footnotes xmlns:w="${W}">` +
          `<w:footnote w:type="separator" w:id="-1"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:type="continuationSeparator" w:id="0"><w:p><w:r><w:separator/></w:r></w:p></w:footnote>` +
          `<w:footnote w:id="1"><w:p><w:r><w:t>Note ${'note '.repeat(noteWords)}</w:t></w:r></w:p></w:footnote>` +
          '</w:footnotes>'
      ),
    });
  }

  const layoutShape = (layout: SemanticLayout): string =>
    JSON.stringify(
      layout.pages.map((page) => ({
        index: page.index,
        box: page.box,
        contentBox: page.contentBox,
        fragments: page.fragments.map((f) => ({
          kind: f.kind,
          id: f.id,
          box: f.box,
          ...(f.kind === 'paragraph'
            ? { paragraphId: f.paragraphId, range: f.range, lines: f.lines.length }
            : {}),
        })),
        footnoteHeight: page.footnotes?.box.height ?? 0,
      }))
    );

  function notesFor(bytes: Uint8Array): ReturnType<typeof loadNotesDoc> {
    const { part, notes } = loadNotesDoc(bytes);
    const props = notes.footnotePropsBySection[0]!;
    const enProps = notes.endnotePropsBySection[0]!;
    return {
      part,
      notes: {
        ...notes,
        footnotePropsBySection: [props, props, props],
        endnotePropsBySection: [enProps, enProps, enProps],
      },
    };
  }

  test('a note that grows in the first of three sections matches a clean pass', () => {
    const { part, notes } = notesFor(multiSectionFootnoteDoc(20));
    const session = createLayoutSession();
    const first = layoutSemanticDocument(part, 1, {
      measurer: notes.measurer,
      notes,
      session,
      producer: 'notes-section-locality',
    });
    // The note stands on section 0's last page; sections 1 and 2 hold one page each.
    expect(first.pages.length).toBe(5);
    const area = first.pages[2]!.footnotes!.box.height;

    // The edit grows the note.
    const { part: editedPart, notes: editedNotes } = notesFor(multiSectionFootnoteDoc(60));
    const incremental = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      session,
      producer: 'notes-section-locality',
    });
    expect(incremental.pages[2]!.footnotes!.box.height).toBeGreaterThan(area);

    const clean = layoutSemanticDocument(editedPart, 2, {
      measurer: editedNotes.measurer,
      notes: editedNotes,
      producer: 'notes-section-locality',
    });
    expect(layoutShape(incremental)).toBe(layoutShape(clean));
  });
});
