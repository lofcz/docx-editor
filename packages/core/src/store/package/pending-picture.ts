// A picture whose bytes are still on their way.
//
// Pasted web content names its pictures by address. The document never links to an address: a
// link would load again wherever the file is opened. It holds a small gray PNG instead, a real
// picture that every reader shows, and the PNG says in a text chunk which address belongs here,
// which sides of the picture the page stated, and how large it may become. The host loads the
// address, and the bytes take the place of the PNG. A document that was saved in between still knows what is missing.

/** The sides of the picture that the source stated. The picture's own shape gives the others. */
export type StatedPictureSides = 'both' | 'width' | 'height' | 'none';

export interface PendingPicture {
  readonly source: string;
  readonly stated: StatedPictureSides;
  /** The largest extent the place gives it, in EMU. */
  readonly maxCx: number;
  readonly maxCy: number;
}

const SIGNATURE = [0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a];
const KEYWORD = 'docx-editor-picture';
/** A pending picture is small: an address of 4096 characters and a pixel. */
const MAX_BYTES = 8192;
const MAX_SOURCE = 4096;
/** Signature, then the 25 bytes of `IHDR`. The text chunk comes next. */
const TEXT_CHUNK_AT = 33;

const CRC_TABLE = Uint32Array.from({ length: 256 }, (_, index) => {
  let value = index;
  for (let bit = 0; bit < 8; bit += 1) {
    value = value & 1 ? 0xedb88320 ^ (value >>> 1) : value >>> 1;
  }
  return value >>> 0;
});

function chunk(type: string, data: Uint8Array): Uint8Array {
  const out = new Uint8Array(data.length + 12);
  const view = new DataView(out.buffer);
  view.setUint32(0, data.length);
  for (let at = 0; at < 4; at += 1) out[4 + at] = type.charCodeAt(at);
  out.set(data, 8);
  let crc = 0xffffffff;
  for (let at = 4; at < data.length + 8; at += 1) {
    crc = CRC_TABLE[(crc ^ out[at]!) & 0xff]! ^ (crc >>> 8);
  }
  view.setUint32(data.length + 8, (crc ^ 0xffffffff) >>> 0);
  return out;
}

const HEADER = chunk('IHDR', Uint8Array.of(0, 0, 0, 1, 0, 0, 0, 1, 8, 0, 0, 0, 0));
/** One light gray pixel in a stored deflate block, with its Adler-32. */
const PIXEL = chunk(
  'IDAT',
  Uint8Array.of(0x78, 0x01, 0x01, 0x02, 0x00, 0xfd, 0xff, 0x00, 0xe8, 0x00, 0xea, 0x00, 0xe9)
);
const END = chunk('IEND', new Uint8Array(0));

/** The placeholder for the picture at `source`, or null when the address cannot be one. */
export function pendingPictureBytes(picture: PendingPicture): Uint8Array | null {
  const { source, stated, maxCx, maxCy } = picture;
  if (source.length > MAX_SOURCE || !/^https?:[\x21-\x7e]+$/.test(source)) return null;
  const text = `${KEYWORD}\0${stated} ${Math.round(maxCx)} ${Math.round(maxCy)} ${source}`;
  const parts = [
    Uint8Array.from(SIGNATURE),
    HEADER,
    chunk(
      'tEXt',
      Uint8Array.from(text, (character) => character.charCodeAt(0))
    ),
    PIXEL,
    END,
  ];
  const bytes = new Uint8Array(parts.reduce((sum, part) => sum + part.length, 0));
  let at = 0;
  for (const part of parts) {
    bytes.set(part, at);
    at += part.length;
  }
  return bytes;
}

/** What picture some bytes stand for, or null when they are a picture of their own. */
export function pendingPictureOf(bytes: Uint8Array): PendingPicture | null {
  if (bytes.length > MAX_BYTES || bytes.length < TEXT_CHUNK_AT + 12) return null;
  if (SIGNATURE.some((byte, at) => bytes[at] !== byte)) return null;
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  const length = view.getUint32(TEXT_CHUNK_AT);
  const start = TEXT_CHUNK_AT + 8;
  if (start + length > bytes.length) return null;
  const text = String.fromCharCode(...bytes.subarray(TEXT_CHUNK_AT + 4, start + length));
  if (!text.startsWith(`tEXt${KEYWORD}\0`)) return null;
  const match = /^(both|width|height|none) (\d{1,9}) (\d{1,9}) (https?:[\x21-\x7e]+)$/.exec(
    text.slice(KEYWORD.length + 5)
  );
  return match === null
    ? null
    : {
        stated: match[1] as StatedPictureSides,
        maxCx: Number(match[2]),
        maxCy: Number(match[3]),
        source: match[4]!,
      };
}

/** The extent within `maxCx` by `maxCy`, in the shape it has. Only ever shrinks. */
export function extentWithin(
  cx: number,
  cy: number,
  maxCx: number,
  maxCy: number
): { readonly cx: number; readonly cy: number } {
  const scale = Math.min(1, maxCx / cx, maxCy / cy);
  return { cx: Math.max(1, Math.round(cx * scale)), cy: Math.max(1, Math.round(cy * scale)) };
}
