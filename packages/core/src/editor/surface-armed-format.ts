// The format armed at a caret, and what the toolbar reads through it.

import type { SemanticPosition } from '../layout/semantic-interaction.ts';
import type { TreeDocxSessionView } from '../binding/tree-session.ts';
import type {
  FormattingDisplayMode,
  FormattingRevisionAuthorFilter,
  OoxmlPart,
} from '@docx-editor.dev/core/store';
import { findNode } from '@docx-editor.dev/core/store';
import {
  clearsRunValue,
  formattingRunAt,
  mergedProperties,
  propertyContainer,
} from '../store/store/direct-properties.ts';
import { wmlAttributeValue, wmlChildNamed } from '../store/store/tree-op-table-shared.ts';
import type { SurfaceProperty } from './surface-formatting.ts';

/** The armed list after `incoming`. A clear stays in the list: it restores the inherited value. */
export function armedWith(
  pending: readonly SurfaceProperty[],
  incoming: SurfaceProperty
): readonly SurfaceProperty[] {
  const clears = clearsRunValue(incoming);
  const next = clears
    ? [...pending.filter((entry) => entry.localName !== incoming.localName), incoming]
    : mergedProperties(pending, incoming);
  if (incoming.localName !== 'shd') return next;
  // Shading replaces the highlight that would paint over it.
  const highlight: SurfaceProperty = clears
    ? { localName: 'highlight' }
    : { localName: 'highlight', attributes: { val: 'none' } };
  return [...next.filter((entry) => entry.localName !== 'highlight'), highlight];
}

/** The mark's face first, so an armed format still answers over it, its clears included. */
export function armedOverMarkFace(
  markFace: readonly SurfaceProperty[] | null | undefined,
  pending: readonly SurfaceProperty[] | null
): readonly SurfaceProperty[] | null {
  if (!markFace) return pending;
  const armed = pending ?? [];
  return [
    ...markFace.filter((face) => !armed.some((entry) => entry.localName === face.localName)),
    ...armed,
  ];
}

/** The inherited face at `point` that an armed clear of the font or its size shows, if any. */
export function fontsBehindClears(
  pending: readonly SurfaceProperty[] | null,
  session: Pick<TreeDocxSessionView, 'effectiveRunDefaults'>,
  part: OoxmlPart,
  point: SemanticPosition,
  displayMode: FormattingDisplayMode,
  authorFilter: FormattingRevisionAuthorFilter | undefined,
  defaultFontFamily: () => string | null
): ReturnType<TreeDocxSessionView['effectiveRunDefaults']> | undefined {
  const cleared = pending?.some(
    (entry) => ['rFonts', 'sz', 'szCs'].includes(entry.localName) && clearsRunValue(entry)
  );
  if (!cleared) return undefined;
  const paragraph = findNode(part, point.paragraphId);
  const run = paragraph
    ? formattingRunAt(paragraph, point.offset, displayMode, authorFilter)
    : null;
  const properties = propertyContainer(run ?? paragraph, 'runProperties', 'rPr');
  const character =
    properties && properties.kind !== 'textValue' && wmlChildNamed(properties, 'rStyle');
  const styleId = character && wmlAttributeValue(character, 'val');
  const inherited = session.effectiveRunDefaults(
    point.paragraphId,
    styleId ? [{ localName: 'rStyle', attributes: { val: styleId } }] : []
  );
  return { ...inherited, fontFamily: inherited.fontFamily ?? defaultFontFamily() };
}
