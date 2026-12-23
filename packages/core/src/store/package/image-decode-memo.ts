// The picture decodes that each decode port has finished, by content and limits.
//
// A host that reloads the same document makes a new package, so a new lookup, for every load,
// and so does each edit that changes the media of a package. The pictures are the same bytes: a
// port that decoded them once answers the same again, so a later lookup on that port skips the
// decode and can answer at once (`peekImageResource`). Keyed by the port, so the memory lives as
// long as the port: the editor keeps one port for its lifetime.

import { IMAGE_RESOURCE_HARD_CEILINGS, type ImageResourceLimits } from '../runtime/limits.ts';
import type {
  ImageDecodePort,
  SupportedImageMime,
  ValidatedRasterHeader,
} from './image-resources.ts';
import { sha256FontBytes } from './sha256.ts';

/** The density of a picture whose file states none. */
export const DEFAULT_DPI = 96;

/** What a successful raster decode established about some bytes: all the ready state needs. */
export interface DecodedRaster {
  readonly pixelWidth: number;
  readonly pixelHeight: number;
  readonly dpiX: number;
  readonly dpiY: number;
}

/** Most decodes one port remembers; each entry is a few numbers. */
const MAX_REMEMBERED_DECODES = 1024;

const decodeMemos = new WeakMap<ImageDecodePort, Map<string, DecodedRaster>>();
/**
 * The byte lengths each port has decoded. Check the length before hashing bytes for a memo lookup.
 * The server header decoder can resolve new pictures directly and bypasses this memo.
 */
const decodedLengths = new WeakMap<ImageDecodePort, Set<number>>();

const IMAGE_LIMIT_IDENTITY_KEYS = Object.keys(
  IMAGE_RESOURCE_HARD_CEILINGS
) as (keyof ImageResourceLimits)[];

export function limitsIdentityKey(limits: ImageResourceLimits): string {
  return IMAGE_LIMIT_IDENTITY_KEYS.map((key) => `${key}=${limits[key]}`).join('\0');
}

export function decodeMemoKey(
  contentId: string,
  mime: SupportedImageMime,
  limits: ImageResourceLimits
): string {
  return `${contentId}\0${mime}\0${limitsIdentityKey(limits)}`;
}

/** Whether the port decoded bytes of this length, so that a lookup by content can hit. */
export function hasDecodedLength(port: ImageDecodePort, byteLength: number): boolean {
  return decodedLengths.get(port)?.has(byteLength) === true;
}

export function rememberedDecode(port: ImageDecodePort, key: string): DecodedRaster | undefined {
  return decodeMemos.get(port)?.get(key);
}

export function rememberDecode(
  port: ImageDecodePort,
  key: string,
  byteLength: number,
  decoded: DecodedRaster
): void {
  let memo = decodeMemos.get(port);
  if (!memo) decodeMemos.set(port, (memo = new Map()));
  memo.delete(key);
  memo.set(key, decoded);
  if (memo.size > MAX_REMEMBERED_DECODES) memo.delete(memo.keys().next().value!);
  let lengths = decodedLengths.get(port);
  if (!lengths) decodedLengths.set(port, (lengths = new Set()));
  if (lengths.size < MAX_REMEMBERED_DECODES) lengths.add(byteLength);
}

/** The extent of a decode with the density that the file states, or else the decoder. */
export function settledDecode(
  header: Pick<ValidatedRasterHeader, 'dpiX' | 'dpiY'>,
  decoded: DecodedRaster
): DecodedRaster {
  const density = (stated: number | undefined, found: number): number =>
    stated ?? (Number.isFinite(found) && found > 0 ? found : DEFAULT_DPI);
  return {
    pixelWidth: decoded.pixelWidth,
    pixelHeight: decoded.pixelHeight,
    dpiX: density(header.dpiX, decoded.dpiX),
    dpiY: density(header.dpiY, decoded.dpiY),
  };
}

/**
 * Remember the decode that checked a picture before its commit: the first layout with the picture
 * then shows it, instead of a second decode and a second layout.
 */
export function rememberCheckedDecode(
  port: ImageDecodePort,
  bytes: Uint8Array,
  mime: SupportedImageMime,
  header: ValidatedRasterHeader,
  decoded: DecodedRaster,
  limits: ImageResourceLimits
): void {
  rememberDecode(
    port,
    decodeMemoKey(sha256FontBytes(bytes), mime, limits),
    bytes.length,
    settledDecode(header, decoded)
  );
}
