import type {
  BlockFragmentRecord,
  ParagraphBorderStrokeRecord,
  ParagraphFragmentRecord,
  SemanticLayout,
} from '@docx-editor.dev/core/layout';
import { forEachSemanticStory } from '@docx-editor.dev/core/layout';

type RuleEdge = ParagraphBorderStrokeRecord['edge'];

/**
 * The rule under each paragraph that the paragraph below it draws.
 *
 * Paragraphs with the same borders form one group, and a `w:between` rule (ECMA-376 Part 1
 * §17.3.1.5) separates them. Layout publishes that rule on the lower paragraph, so the upper
 * one has no stroke of its own although a line closes it.
 */
export function rulesOfNextParagraph(layout: SemanticLayout): ReadonlyMap<string, RuleEdge> {
  const rules = new Map<string, RuleEdge>();
  // The two paragraphs can stand on two pages.
  let bodyEnd: BlockFragmentRecord | undefined;
  forEachSemanticStory(layout, ({ story, host }) => {
    const fragments = story === 'body' && bodyEnd ? [bodyEnd, ...host.fragments] : host.fragments;
    if (story === 'body') bodyEnd = fragments.at(-1);
    for (let index = 1; index < fragments.length; index += 1) {
      const above = fragments[index - 1]!;
      const below = fragments[index]!;
      if (above.kind !== 'paragraph' || below.kind !== 'paragraph') continue;
      const rule = below.borders?.find((border) => border.side === 'between');
      if (rule) rules.set(above.paragraphId, rule.edge);
    }
  });
  return rules;
}

/** The rule that closes a paragraph: its bottom rule, or the one that the next paragraph draws. */
export function closingRule(
  fragments: readonly ParagraphFragmentRecord[],
  next: ReadonlyMap<string, RuleEdge> | undefined
): RuleEdge | undefined {
  return (
    fragments
      .flatMap((fragment) => fragment.borders ?? [])
      .find((border) => border.side === 'bottom')?.edge ?? next?.get(fragments[0]!.paragraphId)
  );
}
