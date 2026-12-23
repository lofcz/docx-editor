// One paint at a time (paginated-surface seam).
//
// A paint calls code that is not its own: observers that lend painted elements, overlays, the
// proofing module. Such code can read the layout, or commit an edit. If that ran another paint
// inside the first one, the newer pages were written first and the older ones over them, and
// the surface counted the newer ones as painted: the page then showed old text until the next
// edit. So a paint that is asked for during a paint is owed, and runs when the first one ends.

export interface PaintTurn {
  /** Starts a paint. False inside another one: this paint is owed to its end. */
  begin(notifyChange: boolean): boolean;
  /** The pages are written. Readers of the layout can land waiting input again. */
  written(): void;
  /** The pages are being written: a reader gets the layout of this paint. */
  writing(): boolean;
  /** A paint was asked for since `begin`. */
  owes(): boolean;
  /** Ends the paint. Answers whether the paint owed to it reports a state change, or null. */
  end(): boolean | null;
}

export function createPaintTurn(): PaintTurn {
  let stage: 'idle' | 'writing' | 'written' = 'idle';
  let owed: boolean | null = null;
  return {
    begin(notifyChange) {
      if (stage !== 'idle') {
        owed = owed === true || notifyChange;
        return false;
      }
      stage = 'writing';
      return true;
    },
    written() {
      stage = 'written';
    },
    writing: () => stage === 'writing',
    owes: () => owed !== null,
    end() {
      const answer = owed;
      stage = 'idle';
      owed = null;
      return answer;
    },
  };
}
