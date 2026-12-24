// What the flow of a section reads of a block: prepared once per width and producer, and kept on
// the session between passes (`section-blocks.ts`).
import type { OoxmlElement, OoxmlProperty } from '@docx-editor.dev/core/store';
import type { ResolvedListItem } from './list-resolve.ts';
import type { ParagraphKeeps } from './pagination-keeps.ts';
import type { ParagraphFrame } from './paragraph-frame.ts';
import type { Alignment } from './paragraph-flow.ts';
import type {
  ParagraphBorders,
  ParagraphLineSpacing,
  ParagraphSpacing,
} from './paragraph-style.ts';
import type { ResolvedTabStops } from './paragraph-tabs.ts';

/** Prepass results by block node, valid while the width and producer both hold. */
export type PreparedBlock =
  | {
      readonly kind: 'paragraph';
      readonly frame?: ParagraphFrame;
      readonly paragraph: OoxmlElement;
      readonly props: readonly OoxmlProperty[];
      readonly indent: { left: number; right: number; hanging: number; firstLine: number };
      readonly available: number;
      readonly alignment: Alignment;
      readonly spacing: ParagraphSpacing;
      readonly lineSpacing: ParagraphLineSpacing;
      readonly contextualSpacing: boolean;
      readonly styleId: string | null;
      readonly outlineLevel: number | null;
      readonly borders: ParagraphBorders;
      /**
       * Border identity + indent, for the `w:between` group rule.
       *
       * Indent participates because a group whose members sit at different indents would need
       * a stepped outline; splitting the group there gives each member its own closed box,
       * which is the near miss rather than a rule drawn through the text.
       */
      readonly borderGroupKey: string;
      readonly shading: string | undefined;
      /** Shading + borders + box insets (`paragraphFillGroupKey`); `''` without shading. */
      readonly fillGroupKey: string;
      readonly inheritedRunProperties: readonly OoxmlProperty[];
      readonly markRunProperties: readonly OoxmlProperty[];
      readonly tabStops: ResolvedTabStops;
      /** `w:widowControl` / `w:keepNext` / `w:keepLines`, after the style cascade. */
      readonly keeps: ParagraphKeeps;
      readonly listItem?: ResolvedListItem;
      readonly key: string;
    }
  | {
      readonly kind: 'table';
      readonly table: OoxmlElement;
      readonly key: string;
      /** Where the table starts in the view of the flow (`table-opening.ts`). */
      readonly opening?: import('./table-opening.ts').TableOpening;
    };
