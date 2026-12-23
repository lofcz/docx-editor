import type { LineRecord, StyleSpanRecord } from '../semantic-records.ts';

/**
 * The spans of a line with one for every word and the spaces after it. Layout joins the words of
 * one run where no space between them stretches. Every character of a span is as wide as the
 * others, as the fixed measurer draws them.
 */
export function wordSpans({ spans }: Pick<LineRecord, 'spans'>): StyleSpanRecord[] {
  return spans.flatMap((span) => {
    const words = span.text.match(/[^ ]+ *|^ +/g) ?? [];
    if (words.length < 2) return [span];
    const advance = span.box.width / span.text.length;
    let from = 0;
    return words.map((text) => {
      const start = from;
      from += text.length;
      return {
        ...span,
        text,
        range: { ...span.range, start: span.range.start + start, end: span.range.start + from },
        box: { ...span.box, x: span.box.x + start * advance, width: text.length * advance },
      };
    });
  });
}
