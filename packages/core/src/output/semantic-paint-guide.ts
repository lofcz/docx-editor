// The small text of a phonetic guide (`text-guides.ts`) on a line.

import type { StyleSpanRecord } from '../layout/semantic-records.ts';
import type { TextGuide } from '../layout/text-guides.ts';

/**
 * An inert box without a width that stands where the base text starts. The guide hangs above it, so
 * it takes no room in the line, and no selection or caret goes into it.
 */
export function paintTextGuide(
  document: Document,
  { risePt, parts }: TextGuide,
  base: StyleSpanRecord,
  scale: number,
  paint: (span: StyleSpanRecord) => HTMLElement
): HTMLElement {
  const host = document.createElement('span');
  host.className = 'docx-text-guide';
  host.dataset.docxMarker = '';
  host.setAttribute('contenteditable', 'false');
  host.setAttribute('aria-hidden', 'true');
  Object.assign(host.style, {
    display: 'inline-block',
    position: 'relative',
    width: '0',
    height: '0',
    lineHeight: '0',
    verticalAlign: 'baseline',
    pointerEvents: 'none',
    userSelect: 'none',
  });
  const { paragraphId, start } = base.range;
  for (const { x, width, height, ascent, ...text } of parts) {
    const box = { x: base.box.x + x, y: 0, width, height };
    const element = paint({ ...text, range: { paragraphId, start, end: start }, box });
    Object.assign(element.style, {
      position: 'absolute',
      left: `${x * scale}px`,
      top: `${-(risePt + ascent) * scale}px`,
    });
    host.append(element);
  }
  return host;
}
