/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0 — see packages/docx-to-pdf/LICENSE.md.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import {
  paragraphFragmentsOfBlocks,
  type GroupTextboxStoryRecord,
  type ParagraphFragmentRecord,
  type SemanticDrawingVisit,
} from '@docx-editor.dev/core/layout';
import type { PDFDocument, PDFPage } from 'pdf-lib';
import { pageHeight, rect, type Work } from './context.ts';
import { turnAbout } from './textbox-shape.ts';
import { warpedText } from './vector-shapes.ts';

type GroupOwner = SemanticDrawingVisit['drawing'];
type MemberStory = GroupTextboxStoryRecord['story'];

const membersByOwner = new WeakMap<object, Map<ParagraphFragmentRecord, MemberStory>>();

/**
 * The member story a paragraph of a group drawing belongs to, or null when the drawing is no
 * group or the paragraph is in none of its members. Span buffers key on it, so each member's
 * text is emitted with that member's own clip and turn.
 */
export function groupMemberStoryOf(
  owner: object,
  paragraph: ParagraphFragmentRecord | null | undefined
): MemberStory | null {
  if (!paragraph) return null;
  const members = (owner as Partial<GroupOwner>).groupTextboxStories;
  if (!members) return null;
  let index = membersByOwner.get(owner);
  if (!index) {
    index = new Map();
    for (const member of members) {
      for (const fragment of paragraphFragmentsOfBlocks(member.story.fragments, true)) {
        index.set(fragment, member.story);
      }
    }
    membersByOwner.set(owner, index);
  }
  return index.get(paragraph) ?? null;
}

/**
 * The text of one member, `text`, in its content box, turned about the center of the member box when
 * it turns. `x`/`y` are the member box origin in page coordinates. Bent text stands over it.
 */
export function memberText(
  doc: PDFDocument,
  page: PDFPage,
  member: GroupTextboxStoryRecord,
  text: readonly string[],
  { x, y }: Readonly<{ x: number; y: number }>,
  work: Work
): string[] {
  const height = pageHeight(page);
  const out = ['q'];
  const turn = member.rotationDegrees;
  if (turn !== 0 && Number.isFinite(turn))
    out.push(turnAbout(x + member.box.width / 2, y + member.box.height / 2, turn, height));
  const story = member.story;
  const content = {
    x: x + story.contentOffset.x,
    y: y + story.contentOffset.y,
    width: story.contentWidth,
    height: Math.max(0, story.contentHeight),
  };
  const { flat, bent } = story.warp
    ? warpedText(doc, page, story.warp, text, { x, y }, work)
    : { flat: text, bent: [] };
  out.push('q', `${rect(content, 0, 0, height)} W n`, ...flat, 'Q', ...bent, 'Q');
  return out;
}
