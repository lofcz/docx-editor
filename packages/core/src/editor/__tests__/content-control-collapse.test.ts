import { expect, spyOn, test } from 'bun:test';
import { strFromU8, strToU8, unzipSync, zipSync } from 'fflate';
import { createDocxEditor } from '../docx-editor.ts';
import {
  docx,
  p,
  pWithSection,
  sdt,
  table,
  row,
  cell,
} from '../../automation/__tests__/support/protocol.ts';
import { caretAt } from '../../layout/semantic-interaction.ts';
import { paragraphFragmentsOf } from '../../layout/semantic-records.ts';
import { createKeyDownHandler } from '../surface-input.ts';
import { setSurfaceInlineWidgetMetrics } from '../surface-inline-widget-metrics.ts';
import {
  canonicalOoxmlFingerprint,
  paragraphTextOf,
  parentNodeOf,
  readOoxmlPackage,
  semanticDigest,
} from '@docx-editor.dev/core/store';

function open(body: string, bytes = docx(body)) {
  const container = document.createElement('div');
  document.body.append(container);
  const editor = createDocxEditor({ container, document: bytes });
  const surface = editor.surface!;
  const idOf = (text: string) =>
    surface.session
      .paragraphIds()
      .find((id) => paragraphTextOf(surface.session.part(), id) === text)!;
  const ownerOf = (text: string) =>
    parentNodeOf(surface.session.part(), parentNodeOf(surface.session.part(), idOf(text))!.id)!.id;
  const caret = (text: string) => {
    surface.flushPendingInput();
    return caretAt(surface.layout(), { paragraphId: idOf(text), offset: 0 });
  };
  return {
    editor,
    surface,
    container,
    bytes,
    idOf,
    ownerOf,
    caret,
    close: () => {
      editor.destroy();
      container.remove();
    },
  };
}
async function digest(bytes: Uint8Array) {
  const read = readOoxmlPackage(bytes);
  if (!read.ok) throw Error(read.reason);
  return semanticDigest(read.package.parts.values());
}

test('collapse removes body flow while canonical content, history, and saved semantics stay unchanged', async () => {
  const doc = open(p('Before') + sdt(p('Summary'), p('Hidden body')) + p('After'));
  try {
    const before = canonicalOoxmlFingerprint(doc.surface.session.part());
    const saved = await digest(new Uint8Array(await doc.editor.save()));
    const revision = doc.surface.session.packageRevision();
    const afterY = doc.caret('After')!.y;
    const summaryY = doc.caret('Summary')!.y;
    const followingLine = () =>
      doc.container.querySelector(`.docx-line[data-paragraph-id="${doc.idOf('After')}"]`);
    const originalLine = followingLine();
    expect(originalLine).not.toBeNull();
    const requests = new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]]);
    expect(doc.surface.setCollapsedContentControls(requests)).toEqual({ ok: true });
    expect(doc.caret('After')!.y).toBeLessThan(afterY);
    expect(followingLine()).toBe(originalLine);
    expect(doc.caret('Summary')!.y).toBe(summaryY);
    expect(doc.caret('Hidden body')).toBeNull();
    expect(
      doc.container.querySelector(`[data-paragraph-id="${doc.idOf('Hidden body')}"]`)
    ).toBeNull();
    const snapshot = doc.surface.collapsedContentControls();
    expect(Object.isFrozen(snapshot)).toBe(true);
    expect(doc.surface.setCollapsedContentControls(requests)).toEqual({ ok: true });
    expect(doc.surface.collapsedContentControls()).toBe(snapshot);
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
    expect(doc.surface.session.packageRevision()).toBe(revision);
    expect(doc.surface.state().canUndo).toBe(false);
    expect(await digest(new Uint8Array(await doc.editor.save()))).toEqual(saved);
    expect(doc.surface.collapsedContentControls()).toBe(snapshot);
    expect(doc.surface.setCollapsedContentControls(new Map())).toEqual({ ok: true });
    expect(doc.caret('After')!.y).toBe(afterY);
    expect(followingLine()).toBe(originalLine);
  } finally {
    doc.close();
  }
});

test('a fold leaves the pages before it as they are', () => {
  const doc = open(
    Array.from({ length: 200 }, (_, at) => p(`Before ${at}`)).join('') +
      sdt(p('Summary'), p('Answer')) +
      p('After')
  );
  const owner = doc.ownerOf('Summary');
  try {
    const before = doc.surface.layout().pages;
    expect(before.length).toBeGreaterThan(3);
    for (const requests of [new Map([[owner, doc.idOf('Summary')]]), new Map()]) {
      expect(doc.surface.setCollapsedContentControls(requests).ok).toBe(true);
      doc.surface.flushPendingInput();
      const { placed, total } = doc.surface.state().perf;
      expect(placed).toBeGreaterThan(0);
      expect(placed).toBeLessThan(total / 3);
      expect(doc.surface.layout().pages[0]!.fragments).toEqual(before[0]!.fragments);
    }
  } finally {
    doc.close();
  }
});

test('a returning disclosure has its old places and checks changed host reservations', () => {
  const doc = open(p('Before') + sdt(p('Summary'), p('Answer')) + p('After'));
  const owner = doc.ownerOf('Summary');
  const folded = new Map([[owner, doc.idOf('Summary')]]);
  const change = (open: boolean) => {
    expect(doc.surface.setCollapsedContentControls(open ? new Map() : folded).ok).toBe(true);
    doc.surface.flushPendingInput();
  };
  try {
    change(false);
    change(true);
    const expandedY = doc.caret('After')!.y;
    change(false);
    change(true);
    expect(doc.caret('After')!.y).toBe(expandedY);

    change(false);
    doc.surface.setBlockReservations(new Map([[doc.idOf('Answer'), 40]]));
    change(true);
    expect(doc.surface.state().perf.placed).toBeGreaterThan(0);
    expect(doc.caret('After')!.y).toBeCloseTo(expandedY + 40);
  } finally {
    doc.close();
  }
});

test('the first return to measured disclosure bodies has the settled geometry', () => {
  const field =
    '<w:p><w:sdt><w:sdtPr/><w:sdtContent><w:r><w:t>x</w:t></w:r></w:sdtContent></w:sdt></w:p>';
  const source = sdt(p('First'), field) + sdt(p('Second'), p('Details')) + p('After');
  const live = open(source);
  const fresh = open(source);
  const fold = (closed: boolean) => {
    const requests = new Map<string, string>();
    if (closed) {
      for (const label of ['First', 'Second']) requests.set(live.ownerOf(label), live.idOf(label));
    }
    expect(live.surface.setCollapsedContentControls(requests).ok).toBe(true);
    live.surface.flushPendingInput();
  };
  const measure = (ascent: number) => ({
    measure: () => ({ width: 72, ascent, descent: 6 }),
    revision: String(ascent),
  });
  try {
    fold(true);
    fold(false);
    setSurfaceInlineWidgetMetrics(live.surface, measure(48));
    setSurfaceInlineWidgetMetrics(fresh.surface, measure(48));
    const expected = fresh.caret('After')!.y;
    fold(true);
    fold(false);
    expect(live.caret('After')!.y).toBe(expected);
    fold(true);
    setSurfaceInlineWidgetMetrics(live.surface, measure(96));
    setSurfaceInlineWidgetMetrics(fresh.surface, measure(96));
    fold(false);
    expect(live.caret('After')!.y).toBeGreaterThan(expected);
    expect(live.caret('After')!.y).toBe(fresh.caret('After')!.y);
  } finally {
    live.close();
    fresh.close();
  }
});

test('a null summary replaces the whole answer with a local header and reveals before typing', async () => {
  const doc = open(p('Before') + sdt(p('Secret answer'), p('Hidden details')) + p('After'));
  try {
    const original = canonicalOoxmlFingerprint(doc.surface.session.part());
    const saved = await digest(new Uint8Array(await doc.editor.save()));
    const beforeY = doc.caret('After')!.y;
    const answer = doc.idOf('Secret answer');
    const owner = doc.ownerOf('Secret answer');
    const point = { paragraphId: answer, offset: 6 };
    doc.surface.setSelection({ anchor: point, head: point });
    expect(doc.surface.setCollapsedContentControls(new Map([[owner, null]]))).toEqual({ ok: true });
    doc.surface.flushPendingInput();
    const header = doc.surface
      .layout()
      .pages.flatMap(paragraphFragmentsOf)
      .find((p) => p.paragraphId === answer)!;
    expect(header.box.height).toBeCloseTo(24, 8);
    expect(header.lines).toEqual([]);
    expect(caretAt(doc.surface.layout(), { paragraphId: answer, offset: 0 })).toBeNull();
    expect(
      doc.container
        .querySelector('[data-docx-collapse-placeholder]')
        ?.getAttribute('contenteditable')
    ).toBe('false');
    expect(doc.caret('After')!.y).toBeLessThan(beforeY);
    expect(doc.container.textContent).not.toContain('Secret');
    expect(doc.container.textContent).not.toContain('Hidden details');
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(original);
    expect(doc.surface.state().canUndo).toBe(false);
    expect(await digest(new Uint8Array(await doc.editor.save()))).toEqual(saved);
    doc.surface.type('new ');
    doc.surface.flushPendingInput();
    expect(doc.surface.collapsedContentControls()).toEqual([]);
    expect(paragraphTextOf(doc.surface.session.part(), answer)).toBe('Secretnew  answer');
    expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(original);
  } finally {
    doc.close();
  }
});

test('explicit zero-height placeholders remove all flow and reject invalid heights atomically', async () => {
  const doc = open(p('Before') + sdt(p('Summary'), p('Hidden body')) + p('After'));
  const reference = open(p('Before') + p('After'));
  try {
    const owner = doc.ownerOf('Summary');
    const saved = await digest(new Uint8Array(await doc.editor.save()));
    expect(
      doc.surface.setCollapsedContentControls(new Map([[owner, { placeholderHeightPt: 0 }]]))
    ).toEqual({ ok: true });
    doc.surface.flushPendingInput();
    expect(doc.caret('After')!.y).toBeCloseTo(reference.caret('After')!.y, 8);
    expect(doc.caret('Summary')).toBeNull();
    expect(doc.container.querySelector('[data-docx-collapse-placeholder]')).toBeNull();
    const snapshot = doc.surface.collapsedContentControls();
    expect(snapshot).toEqual([
      { controlId: owner, summaryParagraphId: null, placeholderHeightPt: 0 },
    ]);
    for (const height of [-1, NaN, Infinity, 1584.1]) {
      expect(
        doc.surface.setCollapsedContentControls(new Map([[owner, { placeholderHeightPt: height }]]))
      ).toEqual({ ok: false, reason: 'invalid-placeholder-height' });
      expect(doc.surface.collapsedContentControls()).toBe(snapshot);
    }
    expect(await digest(new Uint8Array(await doc.editor.save()))).toEqual(saved);
    expect(doc.surface.state().canUndo).toBe(false);
    expect(
      doc.surface.setCollapsedContentControls(new Map([[owner, { placeholderHeightPt: 12.5 }]]))
    ).toEqual({ ok: true });
    doc.surface.flushPendingInput();
    const header = doc.surface
      .layout()
      .pages.flatMap(paragraphFragmentsOf)
      .find((fragment) => fragment.localPlaceholder)!;
    expect(header.box.height).toBeCloseTo(12.5, 8);
    expect(header.lines).toEqual([]);
  } finally {
    doc.close();
    reference.close();
  }
});

test('a zero-height fold accepts a leading table without inventing a paragraph anchor', () => {
  const doc = open(
    p('Before') + sdt(table(row(cell(p('Cell answer')))), p('Body answer')) + p('After')
  );
  const reference = open(p('Before') + p('After'));
  try {
    const owner = doc.ownerOf('Body answer');
    expect(
      doc.surface.setCollapsedContentControls(new Map([[owner, { placeholderHeightPt: 0 }]]))
    ).toEqual({ ok: true });
    expect(doc.caret('After')!.y).toBeCloseTo(reference.caret('After')!.y, 8);
    expect(doc.caret('Cell answer')).toBeNull();
    expect(doc.surface.setCollapsedContentControls(new Map([[owner, null]]))).toEqual({
      ok: false,
      reason: 'invalid-summary',
    });
  } finally {
    doc.close();
    reference.close();
  }
});

for (const input of [
  { key: 'x' },
  { key: 'Dead' },
  { key: 'Process' },
  { key: '€', ctrlKey: true, altKey: true },
])
  test(`browser input preflight reveals a hidden caret without replaying ${input.key}`, () => {
    const doc = open(sdt(p('Answer')));
    try {
      const answer = doc.idOf('Answer');
      const point = { paragraphId: answer, offset: 0 };
      doc.surface.setSelection({ anchor: point, head: point });
      doc.surface.setCollapsedContentControls(new Map([[doc.ownerOf('Answer'), null]]));
      doc.surface.flushPendingInput();
      const before = canonicalOoxmlFingerprint(doc.surface.session.part());
      const event = new KeyboardEvent('keydown', { ...input, cancelable: true });
      createKeyDownHandler(doc.surface)(event);
      expect(event.defaultPrevented).toBe(false);
      expect(doc.surface.collapsedContentControls()).toEqual([]);
      expect(caretAt(doc.surface.layout(), point)).not.toBeNull();
      expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
      expect(doc.surface.state().canUndo).toBe(false);
      const pages = doc.container.querySelector<HTMLElement>('.docx-pages')!;
      pages.dispatchEvent(
        new InputEvent('beforeinput', {
          inputType: 'insertText',
          data: 'X',
          bubbles: true,
          cancelable: true,
        })
      );
      doc.surface.flushPendingInput();
      expect(paragraphTextOf(doc.surface.session.part(), answer)).toBe('XAnswer');
      expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
      expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
    } finally {
      doc.close();
    }
  });

test('browser input preflight leaves host controls, prevented events, and composition alone', () => {
  const doc = open(sdt(p('Answer')));
  try {
    const owner = doc.ownerOf('Answer');
    const fold = () => {
      doc.surface.setCollapsedContentControls(new Map([[owner, null]]));
      doc.surface.flushPendingInput();
    };
    const handle = createKeyDownHandler(doc.surface);
    fold();
    const prevented = new KeyboardEvent('keydown', { key: 'x', cancelable: true });
    prevented.preventDefault();
    handle(prevented);
    handle(new KeyboardEvent('keydown', { key: 'x', isComposing: true }));
    handle(new KeyboardEvent('keydown', { key: 'q', ctrlKey: true }));
    const host = document.createElement('div');
    host.dataset.docxHostUi = '';
    const input = document.createElement('input');
    host.append(input);
    doc.container.append(host);
    input.addEventListener('keydown', handle);
    input.dispatchEvent(new KeyboardEvent('keydown', { key: 'x', bubbles: true }));
    expect(doc.surface.collapsedContentControls()).toEqual([
      { controlId: owner, summaryParagraphId: null },
    ]);
    doc.editor.setEditingMode('viewing');
    handle(new KeyboardEvent('keydown', { key: 'x' }));
    expect(doc.surface.collapsedContentControls()).toEqual([
      { controlId: owner, summaryParagraphId: null },
    ]);
    expect(paragraphTextOf(doc.surface.session.part(), doc.idOf('Answer'))).toBe('Answer');
  } finally {
    doc.close();
  }
});

test('browser input preflight leaves visible typing alone when an unrelated fold has stale geometry', () => {
  const doc = open(sdt(p('Hidden answer')) + p('Visible text'));
  const surface = doc.surface;
  try {
    surface.setCollapsedContentControls(new Map([[doc.ownerOf('Hidden answer'), null]]));
    surface.flushPendingInput();
    const point = { paragraphId: doc.idOf('Visible text'), offset: 0 };
    surface.setSelection({ anchor: point, head: point });
    const current = surface.layout();
    // A queued edit can advance selection before the next native paint publishes geometry.
    const stale = spyOn(surface, 'layout').mockReturnValue({ ...current, pages: [] });
    const reselect = spyOn(surface, 'setSelection');
    try {
      const event = new KeyboardEvent('keydown', { key: 'x', cancelable: true });
      createKeyDownHandler(surface)(event);
      expect(event.defaultPrevented).toBe(false);
      expect(reselect).not.toHaveBeenCalled();
      expect(surface.collapsedContentControls()).toHaveLength(1);
    } finally {
      stale.mockRestore();
      reselect.mockRestore();
    }
  } finally {
    doc.close();
  }
});

for (const ranged of [false, true])
  test(`typing reveals its exact hidden destination before editing (range=${ranged})`, () => {
    const doc = open(sdt(p('Summary'), p('Body')) + p('After'));
    try {
      const anchor = { paragraphId: doc.idOf(ranged ? 'Summary' : 'Body'), offset: ranged ? 3 : 4 };
      const head = { paragraphId: doc.idOf('Body'), offset: ranged ? 2 : 4 };
      doc.surface.setSelection({ anchor, head });
      const bodyId = doc.idOf('Body');
      doc.surface.setCollapsedContentControls(
        new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]])
      );
      doc.surface.flushPendingInput();
      expect(caretAt(doc.surface.layout(), head)).toBeNull();
      expect(doc.surface.state().selection).toEqual({ anchor, head });
      let visibleAtCommit = false;
      const beforeRevision = doc.surface.session.packageRevision();
      const stop = doc.surface.observePaint({
        afterPaint: ({ layout }) => {
          if (doc.surface.session.packageRevision() === beforeRevision)
            visibleAtCommit =
              doc.surface.collapsedContentControls().length === 0 && caretAt(layout, head) !== null;
        },
      });
      doc.surface.type('X');
      stop();
      expect(visibleAtCommit).toBe(true);
      expect(doc.surface.collapsedContentControls()).toEqual([]);
      expect(
        doc.surface.session
          .paragraphIds()
          .map((id) => paragraphTextOf(doc.surface.session.part(), id))
      ).toEqual(ranged ? ['SumXdy', 'After'] : ['Summary', 'BodyX', 'After']);
      expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
      expect(paragraphTextOf(doc.surface.session.part(), bodyId)).toBe('Body');
      expect(doc.surface.collapsedContentControls()).toEqual([]);
    } finally {
      doc.close();
    }
  });

test('Enter after a collapsed summary reveals the new body caret before further input', () => {
  const doc = open(sdt(p('Summary'), p('Body')) + p('After'));
  try {
    const point = { paragraphId: doc.idOf('Summary'), offset: 7 };
    doc.surface.setSelection({ anchor: point, head: point });
    expect(
      doc.surface.setCollapsedContentControls(
        new Map([[doc.ownerOf('Summary'), point.paragraphId]])
      )
    ).toEqual({ ok: true });
    doc.surface.splitParagraph();
    doc.surface.flushPendingInput();
    expect(doc.surface.collapsedContentControls()).toEqual([]);
    expect(caretAt(doc.surface.layout(), doc.surface.state().selection.head)).not.toBeNull();
    doc.surface.type('New body');
    doc.surface.flushPendingInput();
    expect(
      doc.surface.session
        .paragraphIds()
        .map((id) => paragraphTextOf(doc.surface.session.part(), id))
    ).toEqual(['Summary', 'New body', 'Body', 'After']);
  } finally {
    doc.close();
  }
});

test('a replacement spanning a fold reveals hidden content with both endpoints outside it', () => {
  const doc = open(p('Before') + sdt(p('Summary'), p('Body')) + p('After'));
  try {
    const before = canonicalOoxmlFingerprint(doc.surface.session.part());
    const anchor = { paragraphId: doc.idOf('Before'), offset: 3 };
    const head = { paragraphId: doc.idOf('After'), offset: 2 };
    const body = { paragraphId: doc.idOf('Body'), offset: 0 };
    doc.surface.setSelection({ anchor, head });
    doc.surface.setCollapsedContentControls(
      new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]])
    );
    doc.surface.flushPendingInput();
    expect(caretAt(doc.surface.layout(), body)).toBeNull();
    const revision = doc.surface.session.packageRevision();
    let revealedSelection: unknown;
    const stop = doc.surface.observePaint({
      afterPaint: ({ layout }) => {
        if (doc.surface.session.packageRevision() === revision && caretAt(layout, body))
          revealedSelection = doc.surface.state().selection;
      },
    });
    doc.surface.type('X');
    stop();
    expect(revealedSelection).toEqual({ anchor, head });
    expect(doc.surface.collapsedContentControls()).toEqual([]);
    expect(
      doc.surface.session
        .paragraphIds()
        .map((id) => paragraphTextOf(doc.surface.session.part(), id))
    ).toEqual(['BefXter']);
    expect(doc.editor.exec({ type: 'undo' }).ok).toBe(true);
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
    expect(doc.surface.state().canUndo).toBe(false);
    expect(doc.editor.exec({ type: 'redo' }).ok).toBe(true);
    expect(
      doc.surface.session
        .paragraphIds()
        .map((id) => paragraphTextOf(doc.surface.session.part(), id))
    ).toEqual(['BefXter']);
  } finally {
    doc.close();
  }
});

test('hidden footnote references reserve no note pages and save their complete canonical notes', async () => {
  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const source = unzipSync(
    docx(
      sdt(p('Summary'), '<w:p><w:r><w:t>Body</w:t><w:footnoteReference w:id="1"/></w:r></w:p>') +
        p('After') +
        '<w:sectPr><w:pgSz w:w="6000" w:h="2400"/><w:pgMar w:top="240" w:right="240" w:bottom="240" w:left="240"/></w:sectPr>',
      undefined,
      { rels: `<Relationship Id="rIdFootnote" Type="${R}/footnotes" Target="footnotes.xml"/>` }
    )
  );
  source['[Content_Types].xml'] = strToU8(
    strFromU8(source['[Content_Types].xml']!).replace(
      '</Types>',
      '<Override PartName="/word/footnotes.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footnotes+xml"/></Types>'
    )
  );
  source['word/footnotes.xml'] = strToU8(
    `<w:footnotes xmlns:w="${W}"><w:footnote w:id="1">` +
      Array.from({ length: 20 }, (_, i) => p(`Note paragraph ${i}`)).join('') +
      '</w:footnote></w:footnotes>'
  );
  const doc = open('', zipSync(source));
  try {
    const saved = await digest(new Uint8Array(await doc.editor.save()));
    const pageCount = doc.surface.layout().pages.length;
    expect(pageCount).toBeGreaterThan(1);
    expect(doc.surface.layout().pages.some((page) => (page.footnotes?.notes.length ?? 0) > 0)).toBe(
      true
    );
    const folded = new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]]);
    for (let visit = 0; visit < 2; visit++) {
      doc.surface.setCollapsedContentControls(folded);
      doc.surface.flushPendingInput();
      expect(doc.surface.layout().pages).toHaveLength(1);
      expect(
        doc.surface.layout().pages.every((page) => (page.footnotes?.notes.length ?? 0) === 0)
      ).toBe(true);
      expect(await digest(new Uint8Array(await doc.editor.save()))).toEqual(saved);
      doc.surface.setCollapsedContentControls(new Map());
      doc.surface.flushPendingInput();
      expect(doc.surface.layout().pages).toHaveLength(pageCount);
    }
  } finally {
    doc.close();
  }
});

test('invalid summaries and unsupported shapes refuse the whole view replacement', () => {
  const doc = open(
    sdt(p('Summary'), p('Body')) +
      sdt(p('Section summary'), pWithSection('Boundary')) +
      table(row(cell(sdt(p('Cell summary'), p('Cell body')))))
  );
  try {
    const owner = doc.ownerOf('Summary');
    expect(
      doc.surface.setCollapsedContentControls(new Map([[owner, doc.idOf('Summary')]]))
    ).toEqual({ ok: true });
    const snapshot = doc.surface.collapsedContentControls();
    for (const [control, summary, reason] of [
      [owner, doc.idOf('Body'), 'invalid-summary'],
      [doc.idOf('Summary'), doc.idOf('Summary'), 'invalid-owner'],
      [doc.ownerOf('Section summary'), doc.idOf('Section summary'), 'unsupported-content'],
    ] as const) {
      expect(doc.surface.setCollapsedContentControls(new Map([[control, summary]]))).toEqual({
        ok: false,
        reason,
      });
      expect(doc.surface.collapsedContentControls()).toBe(snapshot);
    }
  } finally {
    doc.close();
  }
});

test('folds inside table cells compact nested content and preserve exact saved source', async () => {
  const nested = table(row(cell(p('Nested body'))));
  const doc = open(table(row(cell(sdt(p('Cell summary'), p('Cell body'), nested)))) + p('After'));
  try {
    const before = canonicalOoxmlFingerprint(doc.surface.session.part());
    const saved = await digest(new Uint8Array(await doc.editor.save()));
    const openY = doc.caret('After')!.y;
    expect(
      doc.surface.setCollapsedContentControls(
        new Map([[doc.ownerOf('Cell summary'), doc.idOf('Cell summary')]])
      )
    ).toEqual({ ok: true });
    expect(doc.caret('Cell summary')).not.toBeNull();
    expect(doc.caret('Cell body')).toBeNull();
    expect(doc.caret('Nested body')).toBeNull();
    expect(doc.caret('After')!.y).toBeLessThan(openY);
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
    expect(await digest(new Uint8Array(await doc.editor.save()))).toEqual(saved);
    doc.surface.setCollapsedContentControls(new Map());
    expect(doc.caret('After')!.y).toBe(openY);
    expect(doc.caret('Cell body')).not.toBeNull();
    expect(doc.caret('Nested body')).not.toBeNull();
  } finally {
    doc.close();
  }
});

test('explicit local navigation reveals nested owners before native caret placement', () => {
  const doc = open(
    sdt(p('Outer summary'), sdt(p('Inner summary'), p('Hidden body')), p('Outer tail')) + p('After')
  );
  try {
    const requests = new Map([
      [doc.ownerOf('Outer summary'), doc.idOf('Outer summary')],
      [doc.ownerOf('Inner summary'), doc.idOf('Inner summary')],
    ]);
    expect(doc.surface.setCollapsedContentControls(requests)).toEqual({ ok: true });
    expect(doc.caret('Hidden body')).toBeNull();
    const head = { paragraphId: doc.idOf('Hidden body'), offset: 2 };
    doc.surface.setSelection({ anchor: head, head });
    expect(doc.surface.collapsedContentControls()).toEqual([]);
    expect(caretAt(doc.surface.layout(), head)).not.toBeNull();
    expect(doc.surface.state().selection.head).toEqual(head);
    expect(doc.surface.state().canUndo).toBe(false);
  } finally {
    doc.close();
  }
});

test('collapse survives host moves and resets on document replacement', async () => {
  const doc = open(sdt(p('Summary'), p('Body')) + p('After'));
  const moved = document.createElement('div');
  document.body.append(moved);
  try {
    doc.surface.setCollapsedContentControls(
      new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]])
    );
    doc.surface.flushPendingInput();
    const snapshot = doc.surface.collapsedContentControls();
    doc.editor.detach();
    doc.editor.attach(moved);
    expect(doc.surface.collapsedContentControls()).toBe(snapshot);
    expect(doc.caret('Body')).toBeNull();
    await doc.editor.load(doc.bytes);
    expect(doc.editor.surface!.collapsedContentControls()).toEqual([]);
  } finally {
    doc.close();
    moved.remove();
  }
});

test('a reference after folded content still resolves its hidden canonical bookmark', () => {
  const target =
    '<w:p><w:bookmarkStart w:id="1" w:name="Target"/><w:r><w:t>Secret</w:t></w:r><w:bookmarkEnd w:id="1"/></w:p>';
  const reference = '<w:p><w:fldSimple w:instr=" REF Target \\h "/></w:p>';
  const doc = open(sdt(p('Summary'), target) + reference);
  try {
    const refId = doc.surface.session.paragraphIds().at(-1)!;
    const painted = () =>
      doc.container.querySelector(`[data-paragraph-id="${refId}"]`)!.textContent;
    expect(painted()).toContain('Secret');
    doc.surface.setCollapsedContentControls(
      new Map([[doc.ownerOf('Summary'), doc.idOf('Summary')]])
    );
    doc.surface.flushPendingInput();
    expect(painted()).toContain('Secret');
    expect(doc.caret('Secret')).toBeNull();
    const before = canonicalOoxmlFingerprint(doc.surface.session.part());
    doc.container
      .querySelector('a.docx-hyperlink')!
      .dispatchEvent(new MouseEvent('click', { bubbles: true, cancelable: true }));
    expect(doc.surface.collapsedContentControls()).toEqual([]);
    expect(doc.surface.state().selection.head).toMatchObject({
      paragraphId: doc.idOf('Secret'),
      offset: 0,
    });
    expect(doc.caret('Secret')).not.toBeNull();
    expect(canonicalOoxmlFingerprint(doc.surface.session.part())).toBe(before);
  } finally {
    doc.close();
  }
});

test('a visible disclosure keeps its viewport position through page changes and yields to a user scroll', () => {
  const scroller = document.createElement('div');
  scroller.className = 'docx-editor__scroll-container';
  Object.defineProperty(scroller, 'clientHeight', { value: 380 });
  const container = document.createElement('div');
  scroller.append(container);
  document.body.append(scroller);
  const before = Array.from({ length: 43 }, (_, i) => p('First ' + i)).join('');
  const after = Array.from({ length: 60 }, (_, i) => p('Last ' + i)).join('');
  const editor = createDocxEditor({
    container,
    document: docx(before + sdt(p('Summary'), p('Body')) + after),
  });
  const surface = editor.surface!;
  try {
    const part = surface.session.part();
    const id = (text: string) =>
      surface.session.paragraphIds().find((id) => paragraphTextOf(part, id) === text)!;
    const summary = id('Summary');
    const preceding = id('First 42');
    const boundary = surface
      .layout()
      .contentControls!.find((control) => control.level === 'block')!;
    let scale = 1;
    const stop = surface.observePaint({
      afterPaint: (frame) => {
        scale = frame.scale;
      },
    });
    const header = () => {
      const layout = surface.layout();
      const fragment = layout.contentControls!.find((control) => control.id === boundary.id)!
        .fragments[0]!;
      return (layout.pages[fragment.pageIndex]!.contentBox.y + fragment.box.y) * scale;
    };
    scroller.scrollTop = header() - 150;
    const original = scroller.scrollTop;
    const selection = surface.state().selection;
    const revision = surface.session.packageRevision();
    expect(surface.setCollapsedContentControls(new Map([[boundary.id, summary]]))).toEqual({
      ok: true,
    });
    surface.setBlockReservations(new Map([[preceding, 450]]));
    surface.flushPendingInput();
    expect(scroller.scrollTop).toBeGreaterThan(original + 200);
    expect(header() - scroller.scrollTop).toBeCloseTo(150, 1);
    const page = surface.layout().contentControls!.find((control) => control.id === boundary.id)!
      .fragments[0]!.pageIndex;
    expect(
      container.querySelector<HTMLElement>(`.docx-page[data-page-index="${page}"]`)!.dataset
        .materialized
    ).toBe('true');
    expect(surface.session.packageRevision()).toBe(revision);
    expect(surface.state().selection).toEqual(selection);

    // A subsequent widget resize can cross another page boundary.
    surface.setBlockReservations(new Map([[preceding, 58]]));
    surface.flushPendingInput();
    expect(header() - scroller.scrollTop).toBeCloseTo(150, 1);
    // A user can leave the disclosure before the next measured layout reaches the screen.
    expect(surface.setCollapsedContentControls(new Map())).toEqual({ ok: true });
    scroller.scrollTop -= 90;
    const requested = scroller.scrollTop;
    surface.setBlockReservations(new Map());
    surface.flushPendingInput();
    expect(scroller.scrollTop).toBe(requested);
    stop();
  } finally {
    editor.destroy();
    scroller.remove();
  }
});
