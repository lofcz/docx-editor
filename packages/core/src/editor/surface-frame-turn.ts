// Work that a key puts off and that still belongs to the next frame.
//
// The surface puts work off so that keys that already wait land together: typed text, a layout
// pass, a paint. A zero-delay timer alone is not enough. The browser may draw a frame before it
// runs the timer, and that frame shows the page without the key. An animation frame alone is not
// enough either: a hidden tab has none. So the work waits for both, and the first one runs it.

import type { HostTimers } from './host-realm.ts';

export interface FrameTurn {
  /** Runs `run` once, before the next frame is drawn. Answers how to call it off. */
  soon(run: () => void): () => void;
  /**
   * Runs `run` once, right after the event that is being handled, so the next frame needs only to
   * be drawn. While what the last call did is not drawn yet, it waits for that frame: a held key
   * or a fast burst then lands once per frame.
   */
  afterEvent(run: () => void): () => void;
  /** The next frame is about to be drawn: what is put off now would miss it. */
  drawing(): boolean;
}

export function createFrameTurn(
  timers: Pick<
    HostTimers,
    'setTimeout' | 'clearTimeout' | 'requestAnimationFrame' | 'cancelAnimationFrame'
  >
): FrameTurn {
  let drawing = false;
  let undrawn = false;
  function soon(run: () => void): () => void {
    const cancel = (): void => {
      timers.clearTimeout(timer);
      timers.cancelAnimationFrame(frame);
    };
    const timer = timers.setTimeout(() => {
      cancel();
      run();
    }, 0);
    const frame = timers.requestAnimationFrame(() => {
      cancel();
      drawing = true;
      try {
        run();
      } finally {
        drawing = false;
      }
    });
    return cancel;
  }
  return {
    soon,
    afterEvent(run) {
      if (undrawn) return soon(run);
      let live = true;
      queueMicrotask(() => {
        if (!live) return;
        live = false;
        // In a hidden tab no frame comes, and the calls keep to the timer of `soon`.
        undrawn = true;
        timers.requestAnimationFrame(() => {
          undrawn = false;
        });
        run();
      });
      return () => {
        live = false;
      };
    },
    drawing: () => drawing,
  };
}
