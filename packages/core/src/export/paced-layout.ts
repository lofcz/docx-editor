// A layout pass that lets the page work between its steps.
//
// An export that nobody waits for yet, such as the pages of a print view that opens later, must
// not hold the main thread. The pass runs until the pace asks for a pause, waits for it, and goes
// on. A document that changed during a pause makes the rest of the pass worthless, so it stops.

import type { LayoutProgress, LayoutSteps } from '../layout/layout-steps.ts';

/** Asked between two steps of a layout pass: a promise to wait for, or null to go on at once. */
export type LayoutPace = () => Promise<void> | null;

/**
 * Run `steps` at `pace`. Answers null when `current` turned false during a pause; the layout
 * session of the pass then holds a half-finished state and must not be used again.
 */
export async function pacedLayout<T>(
  steps: LayoutSteps<T>,
  pace: LayoutPace,
  current: () => boolean,
  step: <R>(run: () => R) => R,
  /** Told each time the pass reports pages that stand. */
  progress?: (pages: LayoutProgress) => void
): Promise<{ readonly layout: T } | null> {
  for (;;) {
    const next = step(() => steps.next());
    if (next.done) return { layout: next.value };
    if (progress && next.value) progress(next.value);
    const pause = pace();
    if (!pause) continue;
    await pause;
    if (!current()) return null;
  }
}
