// The bytes of a pasted picture arrive after the paste (`package/pending-picture.ts`).
//
// They complete an edit that the user already made, so they are no edit of their own: every state
// of the history that holds the placeholder gets the picture. One undo then takes the whole paste
// back, a redo brings it back with its pictures, and what was typed meanwhile keeps its steps.

import { validateRasterHeader, type SupportedImageMime } from '../package/image-resources.ts';
import { withBinaryParts } from '../package/drawing-package-edit.ts';
import { withPart, type OoxmlPackage } from '../package/ooxml-package.ts';
import type { OoxmlNode, OoxmlPart } from '../package/ooxml-tree.ts';
import { resolveInternalTarget } from '../package/opc-names.ts';
import { extentWithin, pendingPictureOf, type PendingPicture } from '../package/pending-picture.ts';
import { commitInvariantRefusal } from './transaction-commit-invariants.ts';
import { applyDrawingOp } from './tree-op-drawings.ts';
import type { TreePackageStore } from './tree-package-store.ts';

const EMU_PER_PIXEL = 9525;
const DEFAULT_DPI = 96;

function* pendingPartsOf(pkg: OoxmlPackage): Generator<readonly [string, PendingPicture]> {
  for (const [name, bytes] of pkg.partBytes) {
    const pending = pendingPictureOf(bytes);
    if (pending !== null) yield [name.startsWith('/') ? name : `/${name}`, pending];
  }
}

/** The addresses of the pictures that the document still waits for, each once. */
export function pendingPictureSources(pkg: OoxmlPackage): readonly string[] {
  return [...new Set([...pendingPartsOf(pkg)].map(([, { source }]) => source))];
}

/** The drawings of a part that show one of the relationships, with the extent each has. */
function drawingsShowing(
  nodes: readonly OoxmlNode[],
  relationshipIds: ReadonlyMap<string, PendingPicture>
): {
  readonly id: string;
  readonly pending: PendingPicture;
  readonly cx: number;
  readonly cy: number;
}[] {
  const found: ReturnType<typeof drawingsShowing> = [];
  const attribute = (node: OoxmlNode, name: string): string | undefined =>
    node.kind === 'textValue'
      ? undefined
      : node.attributes.find((entry) => entry.localName === name)?.value;
  const walk = (node: OoxmlNode, drawing: { id: string; cx: number; cy: number } | null): void => {
    if (node.kind === 'textValue') return;
    let inside = drawing;
    if (node.kind === 'drawing') inside = { id: node.id, cx: 0, cy: 0 };
    else if (inside !== null && node.localName === 'extent') {
      inside.cx = Number(attribute(node, 'cx'));
      inside.cy = Number(attribute(node, 'cy'));
    } else if (inside !== null && node.localName === 'blip') {
      const pending = relationshipIds.get(attribute(node, 'embed') ?? '');
      if (pending !== undefined) found.push({ ...inside, pending });
      return;
    }
    for (const child of node.children) walk(child, inside);
  };
  for (const node of nodes) walk(node, null);
  return found;
}

/** The part with the frame of each arrived picture in the shape of the picture. */
function framedPart(
  part: OoxmlPart,
  relationshipIds: ReadonlyMap<string, PendingPicture>,
  natural: { readonly cx: number; readonly cy: number }
): OoxmlPart {
  let next = part;
  for (const { id, pending, cx, cy } of drawingsShowing([part.root], relationshipIds)) {
    const { stated, maxCx, maxCy } = pending;
    const ratio = natural.cy / natural.cx;
    const wanted =
      stated === 'both'
        ? { cx, cy }
        : stated === 'width'
          ? { cx, cy: cx * ratio }
          : stated === 'height'
            ? { cx: cy / ratio, cy }
            : natural;
    const extentEmu = extentWithin(wanted.cx, wanted.cy, maxCx, maxCy);
    if (extentEmu.cx === cx && extentEmu.cy === cy) continue;
    // The caller checks the changed nodes of all frames together.
    const resized = applyDrawingOp(
      next,
      { op: 'resizeDrawing', drawingNodeId: id, extentEmu },
      { deferValidation: true }
    );
    if (resized.ok) next = resized.part;
  }
  return next;
}

/**
 * Put the picture of `source` where the document waits for it, in every state of the history.
 * False when no state waits for it, when the bytes are no picture, and during a composition:
 * the caller asks again after it.
 */
export function fillPendingPicture(
  store: TreePackageStore,
  source: string,
  bytes: Uint8Array,
  mime: SupportedImageMime
): boolean {
  if (store.compositionSessionOpen()) return false;
  const header = validateRasterHeader(bytes, mime);
  if (header === null) return false;
  const natural = {
    cx: Math.round(
      (header.pixelWidth * EMU_PER_PIXEL * DEFAULT_DPI) / (header.dpiX ?? DEFAULT_DPI)
    ),
    cy: Math.round(
      (header.pixelHeight * EMU_PER_PIXEL * DEFAULT_DPI) / (header.dpiY ?? DEFAULT_DPI)
    ),
  };
  // Equal parts and pictures of different states stay equal, so a step in the history that
  // touches neither keeps what the layout knows about them.
  const owned = new Uint8Array(bytes);
  const framed = new WeakMap<OoxmlPart, OoxmlPart>();
  let filled = false;
  store.completeHistory((pkg) => {
    const waiting = new Map(
      [...pendingPartsOf(pkg)].filter(([, entry]) => entry.source === source)
    );
    if (waiting.size === 0) return pkg;
    const touched = new Set<string>();
    let next = withBinaryParts(
      pkg,
      [...waiting.keys()].map((partName) => ({
        partName,
        bytes: owned,
        contentType: mime,
        owned: true,
      }))
    );
    for (const [owner, records] of pkg.relationships) {
      const part = pkg.parts.get(owner);
      if (part === undefined) continue;
      const ids = new Map<string, PendingPicture>();
      for (const record of records) {
        if (record.targetMode === 'External') continue;
        const target = resolveInternalTarget(record.ownerPart, record.rawTarget);
        const pending = target.ok ? waiting.get(target.partName) : undefined;
        if (pending !== undefined) ids.set(record.id, pending);
      }
      if (ids.size === 0) continue;
      let own = framed.get(part);
      if (own === undefined) framed.set(part, (own = framedPart(part, ids, natural)));
      if (own === part) continue;
      next = withPart(next, own);
      touched.add(owner);
    }
    if (commitInvariantRefusal(pkg, next, touched) !== null) return pkg;
    filled = true;
    return next;
  });
  return filled;
}
