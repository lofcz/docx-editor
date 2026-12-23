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
  return {
    soon(run) {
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
    },
    drawing: () => drawing,
  };
}
