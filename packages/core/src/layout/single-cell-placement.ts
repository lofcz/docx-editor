// A w:tc (CT_Tc, ECMA-376 Part 1 §17.4.65) with one ordinary w:p
// (CT_P, §17.3.1.22). The measured lines own the original placement.
// Evicting them releases it, and even an equal replacement must place again.
import type { PendingLine } from './pending-line.ts';
import type { ParagraphFragmentRecord } from './semantic-records.ts';

export const singleCellPlacements = new WeakMap<
  readonly PendingLine[],
  {
    readonly fragment: ParagraphFragmentRecord;
    readonly originX: number;
  }
>();
