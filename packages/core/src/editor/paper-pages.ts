// The pages of an open document as paper shows them.
//
// The editing surface lays the same document out for the screen: block controls take room, folded
// controls hide their content, and a host can project it for print (its own labels, formulas and
// pictures as Word content). Paper has none of the first and all of the last, and the room around
// blocks only where the host asks for it on paper as well. When none of this applies, the layout
// on screen is already the paper layout and is used as it is. Otherwise a
// second layout session lays out the projection. It reads the line breaks the surface already
// found and keeps its own pages, so a later edit lays out only what changed.
//
// Everything that shows pages takes them from here: the print view, the printer, a PDF, a page
// count. They cannot disagree.

import type { HeadlessDocumentView, OoxmlPackage } from '@docx-editor.dev/core/store';
import type { BlockInset, SemanticLayout } from '@docx-editor.dev/core/layout';
import type { ExportSession } from '../export/export-session.ts';
import { headlessViewOfPackages } from '../store/headless-document-view.ts';
import { DEFAULT_REVISION_MARKUP } from '../contracts/revision-markup.ts';
import type { ParagraphLayoutCache } from '../layout/layout-cache.ts';
import { liveSurfaceExportSeedOf } from '../layout/live-surface-export-seed.ts';
import { layoutHasPendingImages } from '../layout/pending-images.ts';
import { paintPrintSheets, type PrintSheets } from '../output/print-sheets.ts';
import type { PaintImageUrlPort, PaintOptions } from '../output/semantic-paint.ts';
import { createBrowserPaintImageUrlPort } from './browser-paint-image-url-port.ts';
import type { PaintedFontFace } from './embedded-font-faces.ts';
import type { PaginatedSurface } from './paginated-surface-contract.ts';
import { paperSourceOf, type PaperSource } from './paper-source.ts';
import { hostWindowOf } from './host-realm.ts';
import { onSurfaceMeasurement } from './surface-measurement.ts';
import { createSurfaceRevisionMarkup } from './surface-revision-markup.ts';
import { writerRestOf } from './writer-rest.ts';

/** Turns the stored document into the one that is printed. It must not change its input. @public */
export type PaperProjection = (pkg: OoxmlPackage) => OoxmlPackage;

/** Laid-out paper pages and what painting them needs. @internal */
export interface PaperLayout {
  readonly layout: SemanticLayout;
  readonly paint: PaintOptions;
  readonly authorSlots: ReadonlyMap<string, number>;
}

/** A reader who wants to see one place before all pages are laid out. @internal */
export interface PaperReader {
  /** Whether the pages so far hold that place. */
  holds(layout: SemanticLayout): boolean;
  /** Those pages. More follow with the finished layout. */
  show(paper: PaperLayout): void;
}

/** Consecutive pages: the position of the first one, from 0, and how many. @public */
export interface PaperRange {
  readonly from: number;
  readonly count: number;
}

/** The paper pages of one open document. @public */
export interface PaperPages {
  /** Replace the projection, for example when a picture of the document has loaded. */
  setProjection(projection: PaperProjection | null): void;
  /** Told when the document, its projection or its fonts changed: the pages can be others. */
  subscribe(onChange: () => void): () => void;
  /**
   * The pages of the document as it is now. Without `urgent` the work waits for idle time.
   * Rejects when the document cannot be laid out or after `dispose`.
   */
  layout(options?: { readonly urgent?: boolean }): Promise<SemanticLayout>;
  /** The last finished pages, when they still match the document. */
  current(): SemanticLayout | null;
  /**
   * The pages with their fonts and pictures, for a view that paints them. A `reader` sees the
   * place it asks for as soon as that stands; the rest then waits for idle time. @internal
   */
  settled(urgent: boolean, reader?: PaperReader): Promise<PaperLayout>;
  /**
   * Build every page, or those of `range`, in `target`, a document that holds nothing else, with
   * the fonts of the editor. Resolves when fonts and pictures are ready to print.
   */
  sheetsIn(target: Document, signal?: AbortSignal, range?: PaperRange): Promise<PrintSheets>;
  /** The faces the pages paint with. @internal */
  faces(): readonly PaintedFontFace[];
  /** Free the second layout and its pictures. */
  dispose(): void;
}

/** Pages that a reader waits for at once, when the place is not on the ones so far. */
const PAGES_FURTHER = 4;
/** How long one slice of layout may run while somebody waits for the pages. */
const URGENT_SLICE_MS = 40;
/** The slice while nobody waits: each one starts when the writer rests. */
const QUIET_SLICE_MS = 8;
/** How often to look whether the document's fonts have arrived. */
const FONT_POLL_MS = 30;
/** Layout time is not a stuck picture: the export session's own limit covers both. */
const LAYOUT_LIMIT_MS = 30 * 60_000;

/** What a host adds to the paper pages of a document. @public */
export interface PaperPagesOptions {
  /**
   * Room around paragraphs and tables of the projected document, in points, by node ID. Give the
   * room that the host also keeps on screen with `setBlockInsets` and that belongs to the text, for
   * example around tables. Then the pages break in the same places. Leave out the frames that only
   * the screen shows.
   */
  readonly blockInsets?: (pkg: OoxmlPackage) => ReadonlyMap<string, BlockInset>;
}

const NO_INSETS: ReadonlyMap<string, BlockInset> = new Map();

/** Open the paper pages of the document on `surface`. @public */
export function openPaperPages(
  surface: PaginatedSurface,
  options: PaperPagesOptions = {}
): PaperPages {
  const source = paperSourceOf(surface);
  if (!source) throw new Error('This surface has no paper pages.');
  return createPaperPages(surface, source, options.blockInsets ?? (() => NO_INSETS));
}

function createPaperPages(
  surface: PaginatedSurface,
  source: PaperSource,
  blockInsets: NonNullable<PaperPagesOptions['blockInsets']>
): PaperPages {
  const { session } = source;
  const view = () => hostWindowOf(surface.hostElement());
  // Each look at another version of the document projects it, so nobody looks while keys come.
  const writer = writerRestOf(surface, () => surface.hostElement());
  let projection: PaperProjection | null = null;
  let projected: { from: OoxmlPackage; by: PaperProjection | null; pkg: OoxmlPackage } | null =
    null;
  let revision = 0;
  let exporting: { key: string; session: ExportSession; images: PaintImageUrlPort | null } | null =
    null;
  let finished: {
    readonly key: string;
    readonly pkg: OoxmlPackage;
    readonly images: PaintImageUrlPort | null;
    paper: PaperLayout;
  } | null = null;
  const listeners = new Set<() => void>();
  let urgent = 0;
  let waiting: { readonly reader: PaperReader; through: number; shown(): void } | null = null;
  let disposed = false;

  const paperPackage = (): OoxmlPackage => {
    const from = session.currentPackage();
    if (projected?.from !== from || projected.by !== projection) {
      const pkg = projection ? projection(from) : from;
      if (projected?.pkg !== pkg) revision += 1;
      projected = { from, by: projection, pkg };
    }
    return projected.pkg;
  };
  const mainPartOf = (pkg: OoxmlPackage) => pkg.parts.get(pkg.mainDocumentPart)!;
  const paperView: HeadlessDocumentView = headlessViewOfPackages({
    currentPackage: paperPackage,
    mainPart: () => mainPartOf(paperPackage()),
    packageRevision: () => {
      paperPackage();
      return revision;
    },
  });

  /** Ends the waits that only somebody who needs the pages now has no time for. */
  const waits = new Set<() => void>();
  let sliceEnd = 0;
  const now = () => performance.now();
  const pause = (): Promise<void> | null => {
    if (now() < sliceEnd) return null;
    return new Promise<void>((resolve) => {
      const go = (ms: number) => {
        waits.delete(hurry);
        cancel?.();
        sliceEnd = now() + ms;
        resolve();
      };
      const hurry = () => go(URGENT_SLICE_MS);
      let cancel: (() => void) | undefined;
      if (urgent > 0) return void view().setTimeout(hurry, 0);
      waits.add(hurry);
      cancel = writer.whenAtRest(() => go(QUIET_SLICE_MS));
    });
  };

  const viewKey = () =>
    `${source.producer()}|${source.displayMode()}|${JSON.stringify(source.revisionMarkup())}`;
  const exportSession = async (key: string) => {
    if (exporting?.key === key) return exporting;
    const { openDocumentForExport } = await import('../export/export-session.ts');
    if (disposed) throw new Error('The paper pages are closed.');
    exporting?.session.dispose();
    const markup = source.revisionMarkup();
    const { paragraphAppearance, fieldDate } = source.options();
    const opened = openDocumentForExport(paperView, {
      measurer: source.measurer(),
      producer: source.producer(),
      warmParagraphCache: source.paragraphCache as ParagraphLayoutCache<never>,
      imageDecodePort: source.decodePort,
      blockInsets,
      displayMode: source.displayMode(),
      ...(markup === DEFAULT_REVISION_MARKUP ? {} : { revisionMarkup: markup }),
      revisionFilter: createSurfaceRevisionMarkup(
        markup,
        () => undefined,
        () => {},
        () => {}
      ).filter(),
      ...(paragraphAppearance ? { paragraphAppearance } : {}),
      ...(fieldDate ? { fieldDate } : {}),
      resourceTimeoutMs: LAYOUT_LIMIT_MS,
      pace: pause,
      early: {
        through: () => waiting?.through,
        show(layout) {
          if (!waiting) return;
          const { reader, shown } = waiting;
          if (!reader.holds(layout)) {
            waiting.through = layout.pages.length + PAGES_FURTHER;
            return;
          }
          waiting = null;
          shown();
          reader.show(paperOf(layout, exporting?.images ?? null));
        },
      },
    });
    if (!opened.ok) throw new Error(`The paper pages did not open: ${opened.reason}`);
    const paper = opened.session;
    const images = createBrowserPaintImageUrlPort({
      mintValidatedBytes: (validatedHandle, contentId) =>
        paper.validatedImageBytes({
          resource: { kind: 'ready', validatedHandle, contentId },
        } as Parameters<ExportSession['validatedImageBytes']>[0]),
    });
    exporting = { key, session: paper, images };
    return exporting;
  };

  const paperOf = (layout: SemanticLayout, images: PaintImageUrlPort | null): PaperLayout => {
    const { fontAlias, defaultFontFamily } = source.options();
    return {
      layout,
      authorSlots: source.authorSlots(),
      paint: {
        ...source.paint(),
        ...(fontAlias ? { fontAlias } : {}),
        ...(defaultFontFamily ? { defaultFontFamily } : {}),
        revisionMarkup: source.revisionMarkup(),
        ...(images ? { imageUrlPort: images } : {}),
      },
    };
  };

  /**
   * The finished pages, when they still match the document. New fonts can give a family another
   * name without another measure: the lines stay, and paint has to know the name.
   */
  const standing = (key: string, pkg: OoxmlPackage): PaperLayout | null => {
    if (finished?.key !== key || finished.pkg !== pkg) return null;
    const { paint, layout } = finished.paper;
    const { fontAlias, defaultFontFamily } = source.options();
    if (paint.fontAlias !== fontAlias || paint.defaultFontFamily !== defaultFontFamily)
      finished.paper = paperOf(layout, finished.images);
    return finished.paper;
  };

  const run = async (): Promise<PaperLayout> => {
    for (;;) {
      if (disposed) throw new Error('The paper pages are closed.');
      if (source.options().fontsPending?.()) {
        await new Promise<void>((resolve) => view().setTimeout(resolve, FONT_POLL_MS));
        continue;
      }
      const key = viewKey();
      const pkg = paperPackage();
      const same = standing(key, pkg);
      if (same) return same;
      // Nothing on screen belongs to the editor alone: both views are the same pages.
      const onScreen =
        pkg === session.currentPackage() && blockInsets(pkg).size === 0
          ? (liveSurfaceExportSeedOf(session)?.paperLayoutFor(pkg) ?? null)
          : null;
      let images = source.imageUrlPort;
      let layout: SemanticLayout;
      if (onScreen && !layoutHasPendingImages(onScreen)) layout = onScreen;
      else {
        const open = await exportSession(key);
        layout = await open.session.layout();
        images = open.images;
      }
      // The document or its fonts can change while the pages are laid out.
      if (viewKey() !== key || paperPackage() !== pkg) continue;
      finished = { key, pkg, images, paper: paperOf(layout, images) };
      return finished.paper;
    }
  };

  let working: Promise<PaperLayout> | null = null;
  const settled = async (soon: boolean, reader?: PaperReader): Promise<PaperLayout> => {
    let hurry = soon;
    if (hurry) {
      urgent += 1;
      for (const go of [...waits]) go();
    }
    const calm = () => {
      if (hurry) urgent -= 1;
      hurry = false;
    };
    const own = reader ? { reader, through: 0, shown: calm } : null;
    if (own) waiting = own;
    try {
      surface.flushPendingInput();
      working ??= run().finally(() => {
        working = null;
      });
      return await working;
    } finally {
      calm();
      if (waiting === own) waiting = null;
    }
  };

  return {
    setProjection(next) {
      if (next === projection) return;
      projection = next;
      for (const listener of [...listeners]) listener();
    },
    subscribe(onChange) {
      const unsubscribe = [session.subscribe(onChange), onSurfaceMeasurement(surface, onChange)];
      listeners.add(onChange);
      return () => {
        listeners.delete(onChange);
        for (const leave of unsubscribe) leave();
      };
    },
    layout: async (options) => (await settled(options?.urgent === true)).layout,
    current: () => standing(viewKey(), paperPackage())?.layout ?? null,
    settled,
    async sheetsIn(target, signal, range) {
      const { layout, paint, authorSlots } = await settled(true);
      signal?.throwIfAborted();
      source.options().paintedFonts?.()?.showIn(target);
      const styles = view().getComputedStyle(surface.hostElement());
      urgent += 1;
      try {
        const sheets = await paintPrintSheets(target.body, layout, {
          ...(range ? { range } : {}),
          paint,
          authorSlots,
          variable: (name) => styles.getPropertyValue(name),
          pause,
          cancelled: () => disposed || signal?.aborted === true,
        });
        try {
          await target.fonts?.ready;
          await Promise.all(
            [...target.querySelectorAll('img')].map((image) =>
              image.decode().catch(() => undefined)
            )
          );
          signal?.throwIfAborted();
        } catch (error) {
          sheets.dispose();
          throw error;
        }
        return sheets;
      } finally {
        urgent -= 1;
      }
    },
    faces: () => source.options().paintedFonts?.()?.faces() ?? [],
    dispose() {
      disposed = true;
      exporting?.session.dispose();
      exporting = null;
      finished = null;
    },
  };
}
