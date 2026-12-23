import type {
  BeforePaint,
  PreserveParagraphRoots,
} from '../output/semantic-paint-paragraph-roots.ts';
export type { PreserveParagraphRoots } from '../output/semantic-paint-paragraph-roots.ts';
import type { ResolvedRunStyle } from '../layout/run-style.ts';
import type { OoxmlPart } from '../store/package/ooxml-tree.ts';
import type { SemanticLayout } from '../layout/semantic-records.ts';

/** A completed page paint, before the editor restores its DOM selection. @public */
export interface SurfacePaintFrame {
  readonly pagesLayer: HTMLElement;
  readonly layout: SemanticLayout;
  readonly part: OoxmlPart;
  readonly scale: number;
  /**
   * Sheets out of view that still show an earlier layout. A later paint brings them up to date:
   * when the keys pause, or when they come near the view. Leave what you placed there.
   */
  readonly waitingPages?: ReadonlySet<number>;
  /**
   * The pages behind the view are still to be laid out. Those of the earlier layout stand there, or
   * none while the document opens, so content on its way from one to the other is on no page. A
   * frame without this follows, also when it changes nothing in view.
   */
  readonly interim?: boolean;
  /**
   * The CSS font-family that a run with this text gets on a page, also on one that is not built.
   * A host sets text of its own in it, where it stands for that run.
   */
  readonly fontFamily: (style: ResolvedRunStyle, text: string) => string | null;
}

/**
 * A host that borrows painted elements for custom document components.
 * Restore borrowed elements in beforePaint. Attach them in afterPaint, so the
 * editor can restore selection against their final position. Never mutate text.
 * @public
 */
export interface SurfacePaintObserver {
  /** Use the last painted frame on registration when this host has no native nodes to restore yet. */
  readonly replayCurrentFrame?: boolean;
  /** Paint keeps native nodes on these materialized pages. Restore all borrowed nodes when the set is absent. */
  beforePaint?(
    retainedPages?: ReadonlySet<number>,
    /** Request a page plan during this call. Restore your loans when the request returns false.
     * A structural plan can replace or remove the affected roots. Recheck slot membership after paint. */
    preserveParagraphRoots?: PreserveParagraphRoots
  ): void;
  afterPaint(frame: SurfacePaintFrame): void;
  /**
   * The pages are about to be laid out again, after more than a key in a line. A host whose insets
   * or reservations follow the document sets them here: this pass then lays out with them. Set
   * after the paint, they need a second pass and a second paint.
   */
  beforeLayout?(): void;
  /**
   * The frame differs from the last one only in the text of paragraphs that kept their lines in
   * place. Every painted element is the same node, also a borrowed one, so `beforePaint` was not
   * called and there is nothing to attach. Without this method the host gets a whole paint.
   */
  textPainted?(frame: SurfacePaintFrame, paragraphIds: ReadonlySet<string>): void;
  /**
   * This host leaves the `waitingPages` of a frame as they are. Then a key paints only the sheets
   * in view, and `beforePaint` counts the waiting ones as retained. Without it, a host that has
   * `beforePaint` gets every sheet up to date with every paint.
   */
  readonly leavesWaitingPages?: boolean;
  /** Release host resources when this surface is destroyed or its document is replaced. */
  destroyed?(): void;
}

/** Release every observer even when one host's cleanup fails. */
export function destroyPaintObservers(observers: Set<SurfacePaintObserver>): void {
  const current = [...observers];
  observers.clear();
  for (const observer of current) {
    try {
      observer.beforePaint?.();
    } catch (error) {
      console.error('Surface observer restoration failed.', error);
    }
    try {
      observer.destroyed?.();
    } catch (error) {
      console.error('Surface observer cleanup failed.', error);
    }
  }
}

/** Reuse the completed frame for observers that can join an existing paint. */
export function createPaintObservers(repaint: () => void, parked: () => boolean) {
  const observers = new Set<SurfacePaintObserver>();
  let lastFrame: SurfacePaintFrame | null = null;
  const callAll = (retainedPages: ReadonlySet<number>, preserve: PreserveParagraphRoots): void => {
    for (const observer of observers) observer.beforePaint?.(retainedPages, preserve);
  };
  return {
    subscribe(observer: SurfacePaintObserver) {
      observers.add(observer);
      if (lastFrame && (!observer.beforePaint || observer.replayCurrentFrame) && !parked())
        observer.afterPaint(lastFrame);
      else if (observer.beforePaint) repaint();
      return () => {
        if (observers.delete(observer)) observer.beforePaint?.();
      };
    },
    /** Whether every host that borrows elements leaves sheets out of view alone. */
    sheetsCanWait: (): boolean =>
      [...observers].every((observer) => !observer.beforePaint || observer.leavesWaitingPages),
    beforeLayout(): void {
      for (const observer of [...observers]) observer.beforeLayout?.();
    },
    preparePaint(): BeforePaint | undefined {
      lastFrame = null;
      // Only compute retained pages when a host borrows painted elements.
      const lenders = [...observers].filter((observer) => observer.beforePaint);
      if (lenders.length === 0) return undefined;
      const keepsText = lenders.every((observer) => observer.textPainted);
      return Object.assign((...paint: Parameters<BeforePaint>) => callAll(...paint), { keepsText });
    },
    /** `written`: the paint wrote text in place, and called no `beforePaint`. */
    afterPaint(frame: SurfacePaintFrame, written: ReadonlySet<string> | null) {
      lastFrame = frame;
      for (const observer of [...observers]) {
        if (!observers.has(observer)) continue;
        if (written && observer.textPainted) observer.textPainted(frame, written);
        else observer.afterPaint(frame);
      }
    },
    destroy() {
      lastFrame = null;
      destroyPaintObservers(observers);
    },
  };
}
