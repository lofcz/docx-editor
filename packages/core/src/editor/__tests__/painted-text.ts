/**
 * The painted text node that holds model offset `start`, and the place in it. Paint joins the
 * plain spans of a line into one, so an offset need not start a span.
 */
export function paintedTextAt(root: ParentNode, start: number): { node: Text; at: number } {
  for (const span of root.querySelectorAll<HTMLElement>('span[data-start][data-end]')) {
    const from = Number(span.dataset.start);
    if (from <= start && start < Number(span.dataset.end))
      return { node: span.firstChild as Text, at: start - from };
  }
  throw new Error(`no painted text holds offset ${start}`);
}
