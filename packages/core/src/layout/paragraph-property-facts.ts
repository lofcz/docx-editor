import type { OoxmlProperty } from '@docx-editor.dev/core/store';
import { twipsToPoints } from '@docx-editor.dev/core/store';
import { paragraphShading } from './ooxml-shading.ts';
import { paragraphKeeps, type ParagraphKeeps } from './pagination-keeps.ts';
import { paragraphAlignment, type Alignment } from './paragraph-alignment.ts';
import { indentTwips, paragraphIndent } from './paragraph-indent.ts';
import {
  paragraphContextualSpacing,
  paragraphLineSpacing,
  type ParagraphLineSpacing,
} from './paragraph-style.ts';

/** What the cascaded properties of a paragraph say, whatever its place and its content. */
export interface ParagraphPropertyFacts {
  readonly indent: {
    readonly left: number;
    readonly right: number;
    readonly hanging: number;
    readonly firstLine: number;
  };
  readonly alignment: Alignment;
  readonly lineSpacing: ParagraphLineSpacing;
  readonly contextualSpacing: boolean;
  readonly shading: string | undefined;
  readonly keeps: ParagraphKeeps;
}

/** Body paragraphs with the same formatting share their list (`paragraph-style-base.ts`). */
const facts = new WeakMap<readonly OoxmlProperty[], ParagraphPropertyFacts>();

export function paragraphPropertyFacts(props: readonly OoxmlProperty[]): ParagraphPropertyFacts {
  let known = facts.get(props);
  if (!known) {
    known = {
      indent: { ...paragraphIndent(props), ...firstLineIndent(props) },
      alignment: paragraphAlignment(props),
      lineSpacing: paragraphLineSpacing(props),
      contextualSpacing: paragraphContextualSpacing(props),
      shading: paragraphShading(props),
      keeps: paragraphKeeps(props),
    };
    facts.set(props, known);
  }
  return known;
}

function firstLineIndent(props: readonly OoxmlProperty[]) {
  let hanging = 0;
  let firstLine = 0;
  for (const property of props) {
    if (property.localName !== 'ind') continue;
    // Both go through the clamp `w:left`/`w:right` already use. `w:ind` is
    // attacker-controlled, and these two were the only indent attributes reaching
    // geometry unbounded — `w:hanging="999999999"` resolved to 50,000,000pt.
    const h = indentTwips(property.attributes?.hanging);
    const f = indentTwips(property.attributes?.firstLine);
    // `w:hanging` and `w:firstLine` are mutually exclusive spellings of one offset.
    // Either stated attribute replaces both; otherwise an inherited hanging may survive
    // firstLine="0" and shift body text into the margin. An ind with neither keeps the offset.
    if (
      property.attributes?.hanging !== undefined ||
      property.attributes?.firstLine !== undefined
    ) {
      // `w:hanging` is `ST_TwipsMeasure`, unsigned: a negative one is not a measurement.
      hanging = h !== null ? Math.max(0, twipsToPoints(h)) : 0;
      // `w:firstLine` is DECLARED unsigned, but the layout model keeps one SIGNED first-line
      // indent and the numbering reader already reads it that way (`numbering-index.ts`).
      // Flattening a negative to zero here rendered a body paragraph flush where it should
      // render a hanging, and made the two readers disagree about the same attribute.
      firstLine = f !== null ? twipsToPoints(f) : 0;
    }
  }
  return { hanging, firstLine };
}
