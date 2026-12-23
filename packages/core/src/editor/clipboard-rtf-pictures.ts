// The pictures of a word processor's clipboard.
//
// Its HTML names picture files on the disk of the source application (`file:///…`), which a page
// cannot read. The same clipboard holds the bytes as hexadecimal text in `text/rtf`. Both name
// the shape: `<img v:shapes>` through the VML beside it, and `\shplid` in the RTF.

export interface RtfPicture {
  /** `i1025` for a picture in the text, `s1026` for a floating one, null when the RTF has none. */
  readonly shape: string | null;
  readonly start: number;
  readonly end: number;
}

/** What the VML beside an `<img>` says of its picture. */
export interface VmlPicture {
  readonly shape: string | null;
  readonly widthPt: number | null;
  readonly heightPt: number | null;
}

/** Groups that repeat a picture in an older format or hold none of the copied text. */
const SKIPPED_GROUP = /^(?:nonshppict|shprslt|listpicture|background|header[lrf]?|footer[lrf]?)$/;
const MAX_RTF_PICTURES = 512;

/** The PNG and JPEG pictures of an RTF text, in document order. Their bytes stay unread. */
export function rtfPictures(rtf: string): readonly RtfPicture[] {
  const pictures: RtfPicture[] = [];
  // Hexadecimal digits match nothing here, so the scan passes a whole picture in one step.
  const token = /[{}]|\\(?:([a-zA-Z]+)(-?\d+)? ?|[^a-zA-Z])/g;
  let depth = 0;
  let skipFrom = 0;
  let floating: { readonly depth: number; shape: string | null } | null = null;
  let picture: {
    readonly depth: number;
    raster: boolean;
    shape: string | null;
    start: number;
    end: number;
  } | null = null;
  let textStart = 0;
  for (let match = token.exec(rtf); match !== null; match = token.exec(rtf)) {
    // The bytes are the longest text directly in the picture's own group.
    if (
      picture !== null &&
      depth === picture.depth &&
      match.index - textStart > picture.end - picture.start
    ) {
      picture.start = textStart;
      picture.end = match.index;
    }
    const word = match[1];
    if (match[0] === '{') depth += 1;
    else if (match[0] === '}') {
      if (picture !== null && depth === picture.depth) {
        if (picture.raster && picture.end > picture.start) {
          pictures.push({ shape: picture.shape, start: picture.start, end: picture.end });
          if (pictures.length >= MAX_RTF_PICTURES) return pictures;
        }
        picture = null;
      }
      if (floating !== null && depth === floating.depth) floating = null;
      if (depth === skipFrom) skipFrom = 0;
      depth -= 1;
    } else if (word === 'bin') {
      token.lastIndex += Math.max(0, Number(match[2] ?? 0));
    } else if (word !== undefined && skipFrom === 0) {
      if (SKIPPED_GROUP.test(word)) skipFrom = depth;
      else if (word === 'shp') floating = { depth, shape: null };
      else if (word === 'shplid' && match[2] !== undefined) {
        if (picture !== null) picture.shape = `i${match[2]}`;
        else if (floating !== null) floating.shape = `s${match[2]}`;
      } else if (word === 'pict') {
        picture = { depth, raster: false, shape: floating?.shape ?? null, start: 0, end: 0 };
      } else if (picture !== null && (word === 'pngblip' || word === 'jpegblip')) {
        picture.raster = true;
      }
    }
    textStart = token.lastIndex;
  }
  return pictures;
}

const NO_DIGIT = 0xff;
/** The value of each hexadecimal digit by its character code. Line breaks stand between them. */
const HEX_DIGIT = Uint8Array.from({ length: 128 }, (_, code) => {
  const value = Number.parseInt(String.fromCharCode(code), 16);
  return Number.isNaN(value) ? NO_DIGIT : value;
});

/** The bytes of one picture, or null when they pass `maxBytes`. */
export function rtfPictureBytes(
  rtf: string,
  picture: RtfPicture,
  maxBytes: number
): Uint8Array | null {
  const bytes = new Uint8Array(Math.min((picture.end - picture.start) >> 1, maxBytes));
  let filled = 0;
  let high = NO_DIGIT;
  for (let at = picture.start; at < picture.end; at += 1) {
    const digit = HEX_DIGIT[rtf.charCodeAt(at)] ?? NO_DIGIT;
    if (digit === NO_DIGIT) continue;
    if (high === NO_DIGIT) high = digit;
    else {
      if (filled === maxBytes) return null;
      bytes[filled++] = (high << 4) | digit;
      high = NO_DIGIT;
    }
  }
  return filled === 0 ? null : bytes.slice(0, filled);
}

const VML_SHAPE = /<v:shape\b[^>]*>/gi;

function pointsOf(style: string, name: 'width' | 'height'): number | null {
  const match = new RegExp(`(?:^|[;'"\\s])${name}\\s*:\\s*(\\d+(?:\\.\\d+)?)pt`, 'i').exec(style);
  const points = match === null ? 0 : Number.parseFloat(match[1]!);
  return points > 0 ? points : null;
}

/** The VML pictures of a clipboard's HTML, by the shape id that `<img v:shapes>` names. */
export function vmlPictures(html: string): ReadonlyMap<string, VmlPicture> {
  const pictures = new Map<string, VmlPicture>();
  for (const [tag] of html.matchAll(VML_SHAPE)) {
    const id = /\bid=(?:"([^"]+)"|'([^']+)'|([^\s>]+))/i.exec(tag);
    const name = id?.[1] ?? id?.[2] ?? id?.[3];
    if (name === undefined) continue;
    const spid = /\bo:spid="([^"]+)"/i.exec(tag)?.[1] ?? name;
    pictures.set(name, {
      shape: /^_x0000_([is]\d+)$/.exec(spid)?.[1] ?? null,
      widthPt: pointsOf(tag, 'width'),
      heightPt: pointsOf(tag, 'height'),
    });
  }
  return pictures;
}

/** The pictures that an HTML clipboard names and its RTF carries. */
export interface ClipboardPictures {
  /** The bytes of the picture an `<img>` with a source outside the clipboard shows. */
  bytesOf(image: Element, maxBytes: number): Uint8Array | null;
  /** The size the source application gives the picture. */
  sizeOf(image: Element): VmlPicture | null;
}

export function clipboardPictures(html: string, rtf: string, body: Element): ClipboardPictures {
  const vml = vmlPictures(html);
  const sizeOf = (image: Element): VmlPicture | null =>
    vml.get(image.getAttribute('v:shapes') ?? '') ?? null;
  const pictures = rtfPictures(rtf);
  const byShape = new Map<string, RtfPicture>();
  for (const picture of pictures) if (picture.shape) byShape.set(picture.shape, picture);
  // An application that names no shapes writes the same pictures in the same order.
  const sources = new Map<string, number>();
  for (const image of body.querySelectorAll('img')) {
    const src = image.getAttribute('src') ?? '';
    if (isFileSource(src) && !sources.has(src)) sources.set(src, sources.size);
  }
  const inOrder = sources.size === pictures.length;
  return {
    sizeOf,
    bytesOf(image, maxBytes) {
      const shape = sizeOf(image)?.shape;
      const picture =
        (shape ? byShape.get(shape) : undefined) ??
        (inOrder ? pictures[sources.get(image.getAttribute('src') ?? '') ?? -1] : undefined);
      return picture === undefined ? null : rtfPictureBytes(rtf, picture, maxBytes);
    },
  };
}

/** Whether a picture source is a file of the source application. */
export function isFileSource(src: string): boolean {
  return /^file:/i.test(src);
}

const NAMES_FILE_PICTURE = /<img\b[^>]*\bsrc\s*=\s*["']?file:/i;

/** The RTF of a paste, read only when its HTML shows pictures it does not carry. */
export function rtfForPictures(
  html: string,
  data: Pick<DataTransfer, 'getData'> | null
): string | undefined {
  if (data === null || !NAMES_FILE_PICTURE.test(html)) return undefined;
  const rtf = data.getData('text/rtf');
  return rtf.length > 0 ? rtf : undefined;
}
