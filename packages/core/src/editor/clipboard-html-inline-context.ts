// What an inline element of the clipboard HTML gives to the content inside it.
//
// The inline walk and the block walk of `clipboard-html-read.ts` share it: HTML lets an inline
// element hold blocks, and then its formatting, its link and its tracked change apply to every
// paragraph inside.

import { escapeXmlAttribute, sanitizeHref } from '../store/package/sinks.ts';
import { clipboardBookmarkName, isClipboardHyperlink } from './clipboard-html-links.ts';
import { clipboardNoteReference } from './clipboard-html-notes.ts';
import type { FlowContext, Projection } from './clipboard-html-projection.ts';
import {
  htmlRevisionOf,
  wrapInRevisions,
  wrapRevisionPieces,
  type HtmlRevision,
} from './clipboard-html-revisions.ts';
import { revisionContextOf } from './clipboard-html-revision-context.ts';
import { applyElementRunProps, applyInlineTag, tagOf } from './clipboard-html-styles.ts';

export interface InlineContext {
  /** The context for the children of the element. */
  readonly ctx: FlowContext;
  /** The tracked change that the element opens, if it opens one. */
  readonly revision: HtmlRevision | null;
}

export function inlineContextOf(
  element: Element,
  style: ReadonlyMap<string, string>,
  ctx: FlowContext,
  desktopHtml: boolean
): InlineContext {
  const tag = tagOf(element);
  // A tracked `<ins>` / `<del>` is a revision, not underline or strike formatting.
  const found = htmlRevisionOf(element, tag, desktopHtml);
  // `w:del` cannot hold `w:ins`: an insertion inside a deletion is struck along with it.
  const nested = found?.kind === 'ins' && ctx.revisions?.some((open) => open.kind === 'del');
  const revision = nested ? null : found;
  let run = found === null ? applyInlineTag(ctx.run, tag) : ctx.run;
  if (
    tag === 'a' &&
    clipboardNoteReference(style) === null &&
    isClipboardHyperlink(element.getAttribute('href'))
  ) {
    // The Hyperlink CHARACTER STYLE, not frozen direct formatting: the host's
    // theme and style definitions then control the link's look.
    run = { ...run, rStyle: 'Hyperlink' };
  }
  return {
    // Never mutate the shared context run: helpers return `base` by identity when idle.
    ctx: revisionContextOf(
      { ...ctx, run: applyElementRunProps(run, element), pre: ctx.pre || tag === 'pre' },
      element,
      style,
      revision
    ),
    revision,
  };
}

/** The `w:hyperlink` start tag for an `href`, or null when the target is not a link. */
export function hyperlinkStartTag(
  href: string | null,
  allocateLink: (target: string) => string
): string | null {
  if (href === null) return null;
  if (href.startsWith('#')) {
    // A fragment-only href never becomes an EXTERNAL relationship: receivers treat
    // that target as a URI and the click errors. Unstorable fragment names are
    // mangled into bookmark names upstream.
    const anchor = clipboardBookmarkName(href.slice(1));
    return anchor === null ? null : `<w:hyperlink w:anchor="${escapeXmlAttribute(anchor)}">`;
  }
  const sanitized = sanitizeHref(href);
  if (!sanitized.ok || sanitized.href.length === 0) return null;
  return `<w:hyperlink r:id="${allocateLink(sanitized.href)}">`;
}

/** The content with the bookmark that an `<a name>` or `<a id>` sets around it. */
export function bookmarked(
  anchor: Element,
  content: string,
  p: Pick<Projection, 'nextBookmarkId'>
): string {
  const name = clipboardBookmarkName(anchor.getAttribute('name') || anchor.getAttribute('id'));
  if (name === null) return content;
  const id = String(p.nextBookmarkId++);
  return (
    `<w:bookmarkStart w:id="${id}" w:name="${escapeXmlAttribute(name)}"/>` +
    `${content}<w:bookmarkEnd w:id="${id}"/>`
  );
}

/** Link the pieces of one paragraph. A hyperlink inside keeps its own target. */
function linkPieces(
  startTag: string,
  revisions: readonly HtmlRevision[] | undefined,
  pieces: readonly string[]
): string[] {
  const out: string[] = [];
  let group = '';
  const close = (): void => {
    if (group.length === 0) return;
    // A hyperlink cannot sit inside `w:ins` / `w:del`; the revisions go inside it instead.
    const content = revisions === undefined ? group : wrapInRevisions(revisions, group);
    out.push(`${startTag}${content}</w:hyperlink>`);
    group = '';
  };
  for (const piece of pieces) {
    if (piece.includes('<w:hyperlink')) {
      close();
      out.push(piece);
    } else group += piece;
  }
  close();
  return out;
}

/** The context for the blocks inside an inline element. */
export function blockContextInInline(
  element: Element,
  style: ReadonlyMap<string, string>,
  ctx: FlowContext,
  desktopHtml: boolean,
  allocateLink: (target: string) => string
): FlowContext {
  const { ctx: inside, revision } = inlineContextOf(element, style, ctx, desktopHtml);
  const around = [...(ctx.around ?? [])];
  if (revision !== null) around.push((pieces) => wrapRevisionPieces(revision, pieces));
  const link =
    tagOf(element) === 'a' ? hyperlinkStartTag(element.getAttribute('href'), allocateLink) : null;
  if (link !== null) around.push((pieces) => linkPieces(link, ctx.revisions, pieces));
  return around.length === 0 ? inside : { ...inside, around };
}

/** The part of the context that goes on in every block inside, whatever the block itself sets. */
export function inheritedContext(ctx: FlowContext): Partial<FlowContext> {
  const { revisions, runChange, originalRunStyle, around, cellWidthPt } = ctx;
  return {
    ...(cellWidthPt === undefined ? {} : { cellWidthPt }),
    ...(revisions === undefined ? {} : { revisions }),
    ...(runChange === undefined ? {} : { runChange }),
    ...(originalRunStyle === undefined ? {} : { originalRunStyle }),
    ...(around === undefined ? {} : { around }),
  };
}

/** The pieces of one paragraph inside the inline elements that hold it. */
export function piecesInContext(ctx: FlowContext, pieces: readonly string[]): readonly string[] {
  if (ctx.around === undefined) return pieces;
  return ctx.around.reduceRight((inner, wrap) => wrap(inner), pieces);
}
