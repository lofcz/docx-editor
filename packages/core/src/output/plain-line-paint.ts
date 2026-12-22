// One painted text node for the plain words of a line.
//
// Paint only: the published line keeps a span per word for hit testing and exporters.

import type { LineRecord, StyleSpanRecord } from '../layout/semantic-records.ts';

/** What a span of ordinary text records. A span with any other field keeps its own element. */
const TEXT_FIELDS: ReadonlySet<string> = new Set([
  'range',
  'text',
  'props',
  'style',
  'fontSlot',
  'box',
  'caretEdges',
  // The blank after the last visible word: the joined span carries the value of that word.
  'lineEndBlankPt',
]);

/** A word boundary can share a DOM range only when the browser can paint its natural advance. */
function plainText(span: StyleSpanRecord, clippedSpace = false): boolean {
  if (
    span.text.length !== span.range.end - span.range.start ||
    !/^[\x20-\x7e\u00c0-\u017f]+$/.test(span.text)
  )
    return false;
  for (const key in span)
    if (
      !TEXT_FIELDS.has(key) &&
      span[key as keyof StyleSpanRecord] !== undefined &&
      !(clippedSpace && key === 'lineEndWhitespace')
    )
      return false;
  return true;
}

/** Layout retains each word for hit testing. Plain, contiguous words share one painted text node. */
export function plainLineForPaint(line: LineRecord): LineRecord {
  const first = line.spans[0];
  if (!first || line.spans.length < 2 || line.drawings?.length || line.hangingMarkBlank)
    return line;
  const { style } = first;
  if (
    style.bold ||
    style.italic ||
    style.underline ||
    style.strike ||
    style.doubleStrike ||
    style.shading ||
    style.highlight ||
    style.shaping ||
    style.horizontalScalePercent !== 100 ||
    style.characterSpacingPt !== 0 ||
    style.border ||
    style.ligatures ||
    !plainText(first)
  )
    return line;
  // A clipped line-end space keeps its own painted width and model range.
  const last = line.spans.at(-1)!;
  const clippedSpace = last.lineEndWhitespace && /^ +$/.test(last.text) ? last : undefined;
  if (clippedSpace && line.spans.length === 2) return line;
  let previous = first;
  for (let index = 1; index < line.spans.length; index++) {
    const span = line.spans[index]!;
    if (
      span.style !== style ||
      span.props !== first.props ||
      span.fontSlot !== first.fontSlot ||
      span.range.paragraphId !== first.range.paragraphId ||
      span.range.start !== previous.range.end ||
      span.box.height !== first.box.height ||
      span.box.y !== first.box.y ||
      Math.abs(span.box.x - (previous.box.x + previous.box.width)) > 0.001 ||
      !(previous.text.endsWith(' ') || span.text.startsWith(' ')) ||
      !plainText(span, span === clippedSpace)
    )
      return line;
    previous = span;
  }
  const words = clippedSpace ? line.spans.slice(0, -1) : line.spans;
  const end = words.at(-1)!;
  const joined = {
    ...first,
    text: words.map((span) => span.text).join(''),
    range: { ...first.range, end: end.range.end },
    box: { ...first.box, width: end.box.x + end.box.width - first.box.x },
    ...(end.lineEndBlankPt === undefined ? {} : { lineEndBlankPt: end.lineEndBlankPt }),
  };
  return {
    ...line,
    spans: clippedSpace ? [joined, clippedSpace] : [joined],
  };
}
