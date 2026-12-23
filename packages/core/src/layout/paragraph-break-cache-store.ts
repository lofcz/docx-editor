import { frozenLine, type PendingLine } from './pending-line.ts';
import type { ParagraphLayoutCache } from './layout-cache.ts';

/**
 * Give lines that were just broken to the cache, which keeps them frozen for every later pass.
 * The caller places the same line objects. A cache that keeps nothing leaves them as they are.
 */
export function storePendingLines(
  cache: ParagraphLayoutCache<readonly PendingLine[]> | undefined,
  key: string | null,
  lines: readonly PendingLine[]
): readonly PendingLine[] {
  if (!cache || key === null) return lines;
  if (cache.retainAcrossPasses !== false) lines.forEach(frozenLine);
  cache.set(key, lines);
  return lines;
}
