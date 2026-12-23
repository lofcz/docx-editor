// The place of each content control in the document order of its index.
//
// An edit moves every control after it. So this keeps the place that a control had when it was last
// written down, and the runs that later edits replaced, and counts on from there when it is asked.

import type { BlockRun } from './block-run.ts';
import type { CollectedControl } from './content-control-collection.ts';

/** After this many edits the places are written down again. */
const MOST_RUNS = 64;

export class ControlPlaces {
  private places = new Map<string, number>();
  /** How many runs a place counts in already, for the controls of the runs. */
  private since = new Map<string, number>();
  private runs: BlockRun[] = [];

  constructor(controls: readonly CollectedControl[]) {
    this.write(controls);
  }

  private write(controls: readonly CollectedControl[]): void {
    this.places = new Map();
    this.since = new Map();
    this.runs = [];
    for (let at = 0; at < controls.length; at += 1) this.places.set(controls[at]!.control.id, at);
  }

  /** Go on from the controls `before` to `after`, which differ in `run`. */
  follow(
    before: readonly CollectedControl[],
    after: readonly CollectedControl[],
    run: BlockRun
  ): void {
    if (this.runs.length === MOST_RUNS) return this.write(after);
    this.runs.push(run);
    const now = new Set<string>();
    for (let at = run.from; at < run.after; at += 1) {
      const { id } = after[at]!.control;
      now.add(id);
      this.places.set(id, at);
      this.since.set(id, this.runs.length);
    }
    for (let at = run.from; at < run.before; at += 1) {
      const { id } = before[at]!.control;
      if (!now.has(id)) this.places.delete(id);
    }
  }

  /** Undefined for a control that the document no longer has. */
  of(control: string): number | undefined {
    let place = this.places.get(control);
    if (place === undefined) return undefined;
    for (let at = this.since.get(control) ?? 0; at < this.runs.length; at += 1) {
      const { before, after } = this.runs[at]!;
      if (place >= before) place += after - before;
    }
    return place;
  }
}
