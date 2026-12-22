// Interactive UI that a host places inside the painted pages, such as an editor in an inline
// widget. Its events and selections belong to the host, not to the document.

/**
 * Host-owned interactive UI that a host places inside the painted pages.
 *
 * Mark the container with `data-docx-host-ui`. Form controls in it keep their own focus and
 * text selection. Their selections are never document positions, so the selection mirror
 * neither adopts them nor writes the document selection over them.
 */
export const HOST_UI_ATTRIBUTE = 'data-docx-host-ui';

/** Whether a DOM node lies inside host-owned UI. Text, element, or null. */
export function isInHostUi(node: Node | null | undefined): boolean {
  const element = node?.nodeType === 1 ? (node as Element) : (node?.parentElement ?? null);
  return !!element?.closest(`[${HOST_UI_ATTRIBUTE}]`);
}

/** Pass document input to the engine while host controls keep their native events. */
export function documentInputHandler<E extends Event>(
  handle: (event: E) => void
): (event: E) => void {
  return (event) => {
    if (!isInHostUi(event.target as Node | null)) handle(event);
  };
}

/** Whether either end of a native selection lies inside host-owned UI. */
export function domSelectionInHostUi(domSelection: Selection | null): boolean {
  if (!domSelection || domSelection.rangeCount === 0) return false;
  return isInHostUi(domSelection.anchorNode) || isInHostUi(domSelection.focusNode);
}
