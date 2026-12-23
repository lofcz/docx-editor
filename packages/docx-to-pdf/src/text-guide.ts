/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/docx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import type { SemanticSpanVisit } from '@docx-editor.dev/core/layout';
import type { PDFPage } from 'pdf-lib';
import type { TextWriter } from './text.ts';

/** The phonetic guide above the text that starts with this span. */
export function guideGlyphs(visit: SemanticSpanVisit, page: PDFPage, text: TextWriter): string[] {
  const { span, absoluteBox } = visit;
  if (!span.guided) return [];
  const { guide } = span.guided;
  const { paragraphId, start } = span.range;
  return guide.parts.map(({ x, width, height, style, ...part }) =>
    text.paint(
      {
        ...visit,
        absoluteBox: { ...absoluteBox, x: absoluteBox.x + x, width, height },
        span: {
          ...{ text: part.text, props: part.props, fontSlot: part.fontSlot },
          range: { paragraphId, start, end: start },
          box: { ...span.box, x: span.box.x + x, width, height },
          style: { ...style, baselineShiftPt: style.baselineShiftPt + guide.risePt },
        },
      },
      page
    )
  );
}
