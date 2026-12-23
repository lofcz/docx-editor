import { afterEach, describe, expect, spyOn, test } from 'bun:test';
import type { SurfaceOverlayFrame } from '../surface-overlay-sheet.ts';
import { paragraphRangeRects } from '../../layout/paragraph-range-rects.ts';
import { docx } from './paginated-surface-fixtures.ts';
import { mountAnchorEditor } from './scroll-to-anchor-fixture.ts';

const cleanups: (() => void)[] = [];
afterEach(() => {
  for (const cleanup of cleanups.splice(0).reverse()) cleanup();
});

const p = (text: string) => `<w:p><w:r><w:t xml:space="preserve">${text}</w:t></w:r></w:p>`;

function mount(bytes = docx(p('First words.') + p('Second words.'))) {
  const mounted = mountAnchorEditor(bytes);
  cleanups.push(mounted.destroy);
  return { ...mounted, surface: mounted.editor.surface! };
}

describe('addOverlay', () => {
  test('paints at once and again after an edit, with the pages of that frame', () => {
    const { surface, host } = mount();
    const frames: SurfaceOverlayFrame[] = [];
    surface.addOverlay('host-marks', (frame) => void frames.push(frame));
    expect(frames).toHaveLength(1);
    expect(host.querySelectorAll('.host-marks')).toHaveLength(1);

    const [first] = surface.session.paragraphIds();
    const width = ({ layout, pages, measurer }: SurfaceOverlayFrame) =>
      paragraphRangeRects(
        layout,
        new Map([[first!, [{ key: 'words', start: 0, end: 99 }]]]),
        pages,
        measurer
      ).reduce((sum, rect) => sum + rect.width, 0);
    const before = width(frames[0]!);
    expect(
      surface.applyAutomationOps(() => [
        { op: 'insertText', paragraphId: first!, offset: 0, text: 'More of ' },
      ]).committed
    ).toBe(true);
    expect(frames.length).toBeGreaterThan(1);
    expect(width(frames.at(-1)!)).toBeGreaterThan(before);
  });

  test('tells the room that a host widget holds below its paragraph', () => {
    const { surface } = mount();
    const frames: SurfaceOverlayFrame[] = [];
    surface.addOverlay('host-marks', (frame) => void frames.push(frame));
    const [first, second] = surface.session.paragraphIds();
    expect(frames[0]!.reservations?.extraAfter(first!) ?? 0).toBe(0);
    surface.setBlockReservations(new Map([[first!, 90]]));
    surface.layout();
    expect(frames.at(-1)!.reservations!.extraAfter(first!)).toBe(90);
    expect(frames.at(-1)!.reservations!.extraAfter(second!)).toBe(0);
  });

  test('is reader furniture: no pointer events, no place for assistive technology, no document change', () => {
    const { surface, host } = mount();
    const revision = surface.session.packageRevision();
    const overlay = surface.addOverlay('host-marks', ({ layer }) => {
      layer.replaceChildren(document.createElement('span'));
    });
    const layer = host.querySelector<HTMLElement>('.host-marks')!;
    expect(layer.style.pointerEvents).toBe('none');
    expect(layer.getAttribute('aria-hidden')).toBe('true');
    overlay.repaint();
    expect(surface.session.packageRevision()).toBe(revision);
    expect(surface.session.canUndo()).toBe(false);
  });

  test('a removed overlay is gone and never paints again', () => {
    const { surface, host } = mount();
    let paints = 0;
    const overlay = surface.addOverlay('host-marks', () => void paints++);
    overlay.remove();
    overlay.repaint();
    surface.applyAutomationOps(() => [
      {
        op: 'insertText',
        paragraphId: surface.session.paragraphIds()[0]!,
        offset: 0,
        text: 'x',
      },
    ]);
    expect(paints).toBe(1);
    expect(host.querySelector('.host-marks')).toBeNull();
  });

  test('a painter that throws does not stop the page or the other overlays', () => {
    const { surface } = mount();
    const report = spyOn(console, 'error').mockImplementation(() => {});
    cleanups.push(() => report.mockRestore());
    surface.addOverlay('broken', () => {
      throw new Error('host fault');
    });
    let paints = 0;
    surface.addOverlay('sound', () => void paints++);
    const id = surface.session.paragraphIds()[0]!;
    expect(
      surface.applyAutomationOps(() => [
        { op: 'insertText', paragraphId: id, offset: 0, text: 'x' },
      ]).committed
    ).toBe(true);
    expect(paints).toBeGreaterThan(1);
    expect(report).toHaveBeenCalled();
  });
});
