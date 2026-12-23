// The size of an element that the surface places on every key.
//
// `offsetWidth` after a write makes the browser lay the page out at once, and it lays the page
// out again after the writes that follow. A watched element is measured when it is first shown.
// After that the browser reports its size, after its own layout and before it draws the frame.

export interface ElementSize {
  readonly width: number;
  readonly height: number;
}

const watched = new WeakMap<HTMLElement, () => ElementSize>();

const measure = (element: HTMLElement): ElementSize => ({
  width: element.offsetWidth,
  height: element.offsetHeight,
});

/** The border box of `element` in CSS pixels. */
export function sizeOf(element: HTMLElement): ElementSize {
  return watched.get(element)?.() ?? measure(element);
}

/** Keeps the size of `element` at hand. `resized` runs after it changed. Returns the release. */
export function watchSize(element: HTMLElement, resized: () => void): () => void {
  let view: Window | null = null;
  let observer: ResizeObserver | null = null;
  let known: ElementSize | null = null;
  const report = (): void => {
    // Measured again when it is shown again.
    if (!element.isConnected) {
      known = null;
      return;
    }
    const before = known;
    known = measure(element);
    if (before && (before.width !== known.width || before.height !== known.height)) resized();
  };
  watched.set(element, () => {
    const now = element.ownerDocument.defaultView;
    if (now !== view) {
      observer?.disconnect();
      view = now;
      known = null;
      observer =
        now && typeof now.ResizeObserver === 'function' ? new now.ResizeObserver(report) : null;
      observer?.observe(element);
    }
    if (!observer) return measure(element);
    return (known ??= measure(element));
  });
  return () => {
    observer?.disconnect();
    watched.delete(element);
  };
}
