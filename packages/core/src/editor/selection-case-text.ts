// Map case over the selected text before distributing its letters back to native runs.
// Whole-language lowercasing supplies contextual forms such as the Greek final sigma.
import type { EditorCommand, ParagraphTextProofing } from '../contracts/editor.ts';
import { graphemeStarts, textSegmenter } from '../store/package/text-segments.ts';

export type CaseMode = Extract<EditorCommand, { type: 'changeCase' }>['mode'];

const CASED = /\p{Cased}/u;

export function caseLetters(
  text: string,
  start: number,
  end: number,
  mode: CaseMode,
  languages: readonly ParagraphTextProofing[]
): { start: number; end: number; text: string }[] | null {
  const input = text.slice(start, end);
  const initial = new Set<number>();
  if (mode === 'capitalizeWords' || mode === 'sentence') {
    const parts = textSegmenter(mode === 'sentence' ? 'sentence' : 'word');
    for (const { segment, index } of parts.segment(input)) {
      const first = segment.search(CASED);
      if (first >= 0) initial.add(index + first);
    }
  }
  const changes: { start: number; end: number; text: string }[] = [];
  const starts = graphemeStarts(text);
  if (start === text.length || !starts.has(start) || !starts.has(end)) return null;
  for (let i = 0; i < languages.length; i++) {
    const span = languages[i]!;
    const lang = span.lang ?? 'und';
    let limit = span.acceptedStart + span.length;
    // Proofing can split a word without changing its casing language.
    while (i + 1 < languages.length) {
      const next = languages[i + 1]!;
      if (next.acceptedStart !== limit || (next.lang ?? 'und') !== lang) break;
      limit += next.length;
      i++;
    }
    const from = Math.max(start, span.acceptedStart);
    const to = Math.min(end, limit);
    if (from >= to) continue;
    const part = text.slice(from, to);
    let lower: string;
    try {
      lower = part.toLocaleLowerCase(lang);
    } catch {
      return null;
    }
    let offset = 0;
    for (const { segment, index } of textSegmenter('grapheme').segment(part)) {
      const upper = segment.toLocaleUpperCase(lang);
      const size = segment.toLocaleLowerCase(lang).length;
      const small = lower.slice(offset, offset + size);
      offset += size;
      const useUpper =
        mode === 'uppercase' ||
        initial.has(from - start + index) ||
        (mode === 'toggle' && segment !== upper);
      const replacement = useUpper ? upper : small;
      if (replacement !== segment)
        changes.push({
          start: from + index,
          end: from + index + segment.length,
          text: replacement,
        });
    }
    if (offset !== lower.length) return null;
  }
  return changes;
}
