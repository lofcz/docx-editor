// Bounded `data:`-URI image projection for the external-HTML read lane — split from
// clipboard-html-read.ts at the max-lines cap. Never fetches: the base64 decode is
// size-capped BEFORE any allocation and the bytes are magic-byte sniffed.

import { sniffImageMime, validateRasterHeader } from '../store/package/image-resources.ts';
import { extentWithin, pendingPictureBytes } from '../store/package/pending-picture.ts';
import { escapeXmlAttribute } from '../store/package/sinks.ts';
import { clipboardDecodeBase64 } from './clipboard-html-base64.ts';
import { isFileSource, type ClipboardPictures } from './clipboard-rtf-pictures.ts';
import { xmlSafeText } from './clipboard-html-xml.ts';
import { imageDimensionPx, parseInlineStyle } from './clipboard-html-styles.ts';

const EMU_PER_POINT = 12_700;
const PIC_NS = 'http://schemas.openxmlformats.org/drawingml/2006/picture';

const DATA_IMAGE_RE =
  /^data:image\/(?:png|jpeg|jpg|gif|bmp|webp|svg\+xml|tiff|tif|x-emf|emf|x-wmf|wmf);base64,([A-Za-z0-9+/=]+)$/i;

const IMAGE_EXTENSIONS: ReadonlyMap<string, string> = new Map([
  ['image/png', 'png'],
  ['image/jpeg', 'jpeg'],
  ['image/gif', 'gif'],
  ['image/bmp', 'bmp'],
  ['image/webp', 'webp'],
  ['image/svg+xml', 'svg'],
  ['image/tiff', 'tiff'],
  ['image/x-emf', 'emf'],
  ['image/x-wmf', 'wmf'],
]);

function clamp(value: number, low: number, high: number): number {
  return Math.min(high, Math.max(low, value));
}

/** The projection state slice the image lane reads and advances. */
export interface HtmlImageProjectionState {
  readonly maxImageBytes: number;
  /** What all pictures together may still take: the fragment they travel in is bounded. */
  mediaBytesLeft: number;
  readonly pictures: ClipboardPictures | null;
  /** Whether the host loads pictures by their address, and the addresses found. */
  readonly linkedPictures: boolean;
  readonly linkedSources: Set<string>;
  readonly desktopHtml: boolean;
  imageCount: number;
  docPrId: number;
  readonly media: Map<string, Uint8Array>;
  readonly mediaExtensions: Map<string, string>;
  /** Media part per `src`, so a repeated image decodes and ships exactly once. */
  readonly mediaBySrc: Map<string, string>;
}

/** The bytes the clipboard holds for a picture. Never fetches. */
function sourceBytes(
  element: Element,
  src: string,
  p: HtmlImageProjectionState
): Uint8Array | null {
  const match = DATA_IMAGE_RE.exec(src);
  if (match) return clipboardDecodeBase64(match[1]!, p.maxImageBytes);
  return isFileSource(src) ? (p.pictures?.bytesOf(element, p.mediaBytesLeft) ?? null) : null;
}

/** The address of a picture that the host can load, or null. */
function linkedSource(src: string, p: HtmlImageProjectionState): string | null {
  if (!p.linkedPictures || !/^https?:\/\//i.test(src)) return null;
  try {
    return new URL(src).href;
  } catch {
    return null;
  }
}

/**
 * Project an image into a media part + rel + inline `w:drawing` run: the bytes that the
 * clipboard carries, or a placeholder for an address that the host loads. `room` is the space
 * where the picture lands, in points.
 */
export function projectHtmlImage(
  element: Element,
  runs: string[],
  p: HtmlImageProjectionState,
  allocateImageRel: (target: string) => string,
  room: { readonly widthPt: number; readonly heightPt: number }
): void {
  const src = element.getAttribute('src');
  if (src === null || src.length > p.maxImageBytes * 2) return;
  const style = parseInlineStyle(element);
  // The attributes of a word processor's `<img>` count points or pixels, by the system it runs
  // on. The shape beside the picture states points.
  const shape = p.pictures?.sizeOf(element);
  let widthPx = shape?.widthPt
    ? shape.widthPt / 0.75
    : imageDimensionPx(element, style, 'width', p.desktopHtml);
  let heightPx = shape?.heightPt
    ? shape.heightPt / 0.75
    : imageDimensionPx(element, style, 'height', p.desktopHtml);
  const [maxCx, maxCy] = [room.widthPt * EMU_PER_POINT, room.heightPt * EMU_PER_POINT];
  const source = linkedSource(src, p);
  const stated =
    widthPx === null
      ? heightPx === null
        ? 'none'
        : 'height'
      : heightPx === null
        ? 'width'
        : 'both';
  // A repeated src reuses its media part: one decode, one part, one rel per use.
  const mediaKey = source === null ? src : `${stated} ${maxCx} ${maxCy} ${source}`;
  const cachedPart = p.mediaBySrc.get(mediaKey);
  const cachedBytes = cachedPart === undefined ? undefined : p.media.get(cachedPart);
  const bytes =
    cachedBytes ??
    (source === null
      ? sourceBytes(element, src, p)
      : pendingPictureBytes({ source, stated, maxCx, maxCy }));
  if (bytes === null || bytes === undefined) return;
  if (cachedBytes === undefined && bytes.length > p.mediaBytesLeft) return;
  const sniffed = sniffImageMime(bytes);
  const extension = IMAGE_EXTENSIONS.get(sniffed);
  if (extension === undefined) return;
  const header =
    source !== null
      ? null
      : sniffed === 'image/png' ||
          sniffed === 'image/jpeg' ||
          sniffed === 'image/gif' ||
          sniffed === 'image/bmp' ||
          sniffed === 'image/webp'
        ? validateRasterHeader(bytes, sniffed)
        : null;

  // A sniffed image whose header does not parse keeps its declared CSS extents,
  // completing a missing axis at the 3:2 fallback ratio.
  if (header !== null) {
    if (widthPx === null && heightPx === null) {
      widthPx = (header.pixelWidth * 96) / (header.dpiX ?? 96);
      heightPx = (header.pixelHeight * 96) / (header.dpiY ?? 96);
    } else if (widthPx !== null && heightPx === null) {
      heightPx = (widthPx * header.pixelHeight) / header.pixelWidth;
    } else if (widthPx === null && heightPx !== null) {
      widthPx = (heightPx * header.pixelWidth) / header.pixelHeight;
    }
  } else if (widthPx !== null && heightPx === null) {
    heightPx = (widthPx * 2) / 3;
  } else if (widthPx === null && heightPx !== null) {
    widthPx = (heightPx * 3) / 2;
  }
  // Unknown extent falls back to 300x200pt.
  // A picture wider than its place would lose its edge there.
  const { cx, cy } = extentWithin(
    widthPx === null ? 3_810_000 : clamp(Math.round(widthPx * 9525), 9525, 30_000_000),
    heightPx === null ? 2_540_000 : clamp(Math.round(heightPx * 9525), 9525, 30_000_000),
    maxCx,
    maxCy
  );

  let partName = cachedBytes === undefined ? undefined : cachedPart;
  if (partName === undefined) {
    p.imageCount += 1;
    partName = `word/media/image${p.imageCount}.${extension}`;
    p.media.set(partName, bytes);
    p.mediaBytesLeft -= bytes.length;
    if (source !== null) p.linkedSources.add(source);
    p.mediaBySrc.set(mediaKey, partName);
    if (!p.mediaExtensions.has(extension)) p.mediaExtensions.set(extension, sniffed);
  }
  const relId = allocateImageRel(partName.replace('word/', ''));
  p.docPrId += 1;
  const alt = escapeXmlAttribute(xmlSafeText((element.getAttribute('alt') ?? '').slice(0, 2048)));
  runs.push(
    '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      `<wp:extent cx="${cx}" cy="${cy}"/><wp:docPr id="${p.docPrId}" name=""${alt.length > 0 ? ` descr="${alt}"` : ''}/>` +
      `<wp:cNvGraphicFramePr/><a:graphic><a:graphicData uri="${PIC_NS}"><pic:pic>` +
      '<pic:nvPicPr><pic:cNvPr id="0" name="" descr=""/><pic:cNvPicPr/></pic:nvPicPr>' +
      `<pic:blipFill><a:blip r:embed="${relId}"/>` +
      '<a:srcRect/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      `<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="${cx}" cy="${cy}"/></a:xfrm>` +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>'
  );
}
