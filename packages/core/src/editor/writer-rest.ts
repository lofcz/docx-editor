// The one place of the editor that says: the writer has stopped.
//
// Some work on the document follows every key, and nobody reads it before the writer looks up: the
// pages below the view, the results of a search, the faces that arrived late, the paper pages. Done
// after each key it would be done again after the next. So it waits here until the writer rests, and
// then goes on in short steps, each in a task of its own, and ends its turn at the next key.
//
// Whoever needs such a result earlier (a print, a scroll, the next match) asks for it and gets it at
// once; the work that waits here is then cancelled. Nothing else in the engine keeps a clock for
// work on the document.

import type { Editor } from '../contracts/editor.ts';
import type { TreeModelChange } from '../store/store/tree-store.ts';
import { hostElementOfEditor, hostTimers, type HostTimers } from './host-realm.ts';
import { isPeerChange } from './paragraph-changes.ts';

/** The writer has stopped after this long without a key, an edit or a new selection. */
export const WRITER_REST_MS = 300;

/** One turn of work in steps: short enough to leave room for a frame. */
const TURN_MS = 12;

export interface WriterRest {
  /** The writer typed, edited or moved the selection. */
  active(): void;
  /** The document changed, by whomever: what follows from it can change again right away. */
  changed(): void;
  /**
   * Run `work` once, in a task of its own, when the writer rests; the first that waits goes first.
   * With `longest` it runs after that many milliseconds at the latest, for work that somebody
   * sees while the writing goes on. With `besidePeers` only this writer holds it back, not the
   * changes of others. Returns the cancel.
   */
  whenAtRest(work: () => void, longest?: number, besidePeers?: boolean): () => void;
  /** Call `step` in short turns while the writer rests, until it answers true. Returns the cancel. */
  workAtRest(step: () => boolean): () => void;
}

interface Waiting {
  readonly work: () => void;
  readonly latest: number;
  readonly besidePeers: boolean;
}

export function createWriterRest(
  timers: Pick<HostTimers, 'setTimeout' | 'clearTimeout'>,
  now: () => number = () => performance.now()
): WriterRest {
  const waiting = new Set<Waiting>();
  let writerLast = -Infinity;
  let changeLast = -Infinity;
  let timer: { readonly handle: number; readonly due: number } | null = null;

  const dueOf = ({ latest, besidePeers }: Waiting): number =>
    Math.min(Math.max(writerLast, besidePeers ? -Infinity : changeLast) + WRITER_REST_MS, latest);

  /** Keys do not touch the timer: when it fires too early, it is set anew. */
  const arm = (): void => {
    let due = Infinity;
    for (const entry of waiting) due = Math.min(due, dueOf(entry));
    if (timer && timer.due <= due) return;
    if (timer) timers.clearTimeout(timer.handle);
    timer =
      due === Infinity
        ? null
        : { due, handle: timers.setTimeout(turn, Math.max(0, Math.ceil(due - now()))) };
  };

  const turn = (): void => {
    timer = null;
    const at = now();
    for (const entry of waiting) {
      if (dueOf(entry) > at) continue;
      waiting.delete(entry);
      // Set first: work that throws must not hold up the others.
      arm();
      return entry.work();
    }
    arm();
  };

  const whenAtRest = (
    work: () => void,
    longest = Infinity,
    besidePeers = false
  ): (() => void) => {
    const entry = { work, latest: now() + longest, besidePeers };
    waiting.add(entry);
    arm();
    return () => void waiting.delete(entry);
  };

  return {
    active: () => void (writerLast = now()),
    changed: () => void (changeLast = now()),
    whenAtRest,
    workAtRest(step) {
      const go = (): void => {
        const until = now() + TURN_MS;
        do if (step()) return;
        while (now() < until);
        cancel = whenAtRest(go);
      };
      let cancel = whenAtRest(go);
      return () => cancel();
    },
  };
}

/** Tell the rest of a commit. A peer's commit changes the document, but this writer still rests. */
export function noteCommit(
  rest: WriterRest,
  change: TreeModelChange,
  localActor: string | undefined
): void {
  rest.changed();
  if (!isPeerChange(change, localActor)) rest.active();
}

const rests = new WeakMap<object, WriterRest>();

/** Let everything that works for `owner`, an editor or a surface, wait for the same rest. */
export function shareWriterRest(owner: object, rest: WriterRest): void {
  rests.set(owner, rest);
}

/** The rest of an editor or a surface. One that shares none is always at rest. */
export function writerRestOf(owner: object, node: () => Node | null | undefined): WriterRest {
  let rest = rests.get(owner);
  if (!rest) rests.set(owner, (rest = createWriterRest(hostTimers(node))));
  return rest;
}

/**
 * Run `work` once, when the writer of `editor` rests: 300 ms without a key, an edit or a new
 * selection. For a part of the host that follows the text and that nobody reads before the writer
 * looks up. It waits in the same line as the editor's own work, in a task of its own. Returns the
 * cancel; asking again while it waits adds a second run, so keep one.
 *
 * @example
 * ```ts
 * let waiting: (() => void) | null = null;
 * editor.on('change', () => {
 *   waiting ??= whenWriterRests(editor, () => {
 *     waiting = null;
 *     showSteps(editor);
 *   });
 * });
 * ```
 *
 * @public
 */
export function whenWriterRests(editor: Editor, work: () => void): () => void {
  return writerRestOf(editor, () => hostElementOfEditor(editor)).whenAtRest(work);
}
