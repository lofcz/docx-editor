// When the breaks that no pass wants any more leave the paragraph cache.

/**
 * Passes between document-wide retention sweeps.
 *
 * Retention only trims memory — the generation TTL tolerates deferral — while the union of
 * live keys it builds costs real time on a large document. So it runs on a stride of
 * published passes instead of on every keystroke; between sweeps the cache grows by at most
 * one re-keyed paragraph per pass. A pass that re-keys much of the document asks for its
 * sweep at once instead (see `retentionPassDue`). The tick lives on each cache instance
 * ({@link ParagraphLayoutCache.retentionPassDue}), so interleaved editors in one process
 * cannot starve each other's sweeps.
 */
const RETENTION_PASS_STRIDE = 8;

/**
 * The share of the live entries that has to be new before a sweep on the stride. A sweep reads
 * every live key, and one key press adds an entry or two: in a long document the sweep waits until
 * there is something to trim, so its cost follows what the edits added.
 */
const RETENTION_NEW_SHARE = 1 / 16;

/** Passes after which a sweep is due without new entries, so the breaks of deleted text go. */
const RETENTION_LONGEST_WAIT = 32;

/**
 * How many retain generations an entry survives without being listed or touched.
 *
 * `retain` receives the keys a pass can NAME cheaply — the top-level block keys plus the
 * registered table-cell keys. Lanes that mint keys the pass cannot enumerate up front
 * (notes, textbox stories) live on this grace period instead: touched entries re-stamp, so
 * only keys no pass has wanted for this many retains are dropped. One retain runs per
 * published layout pass, so the window is "recent passes", not wall time.
 */
export const RETAIN_GENERATION_TTL = 8;

/** The same window in passes, for a cache whose sweeps lie further apart than the stride. */
export const RETAIN_PASS_TTL = RETAIN_GENERATION_TTL * RETENTION_PASS_STRIDE;

/** What a cache knows at the end of a pass. */
export interface SweepState {
  /** Published passes so far, and the pass of the last sweep. */
  readonly passes: number;
  readonly sweptAt: number;
  /** Bytes written since the last sweep, and the live bytes that it named. */
  readonly admittedBytes: number;
  readonly namedBytes: number;
  readonly entries: number;
}

/** Whether a sweep on the stride is due: enough is new, or the last one is long ago. */
export const sweepDue = ({
  passes,
  sweptAt,
  admittedBytes,
  namedBytes,
  entries,
}: SweepState): boolean =>
  passes % RETENTION_PASS_STRIDE === 0 &&
  (admittedBytes >= namedBytes * RETENTION_NEW_SHARE ||
    // A pass for every 16 entries that the sweep reads, so what it adds to a pass is bounded.
    passes - sweptAt >= Math.max(RETENTION_LONGEST_WAIT, entries * RETENTION_NEW_SHARE));

/** One-shot caches sweep on the plain stride. */
export const strideDue = (passes: number): boolean => passes % RETENTION_PASS_STRIDE === 0;
