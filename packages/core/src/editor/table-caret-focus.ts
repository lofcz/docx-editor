/** A replaced table can park Chromium's range in the first paragraph after its structural edit. */
export function restoreFocusedTableCaret(
  pages: HTMLElement,
  sync: { mirrorToDom(): void; noteBrowserSelectionFixup(): void }
): void {
  if (pages.ownerDocument.activeElement !== pages) return;
  sync.mirrorToDom();
  sync.noteBrowserSelectionFixup();
}
