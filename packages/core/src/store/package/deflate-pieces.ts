// Deflated data made of pieces that were compressed one by one.
//
// A DEFLATE stream (RFC 1951) can be cut at a byte boundary after a flush, and the data that
// follows can come from another compressor. A CRC-32 of joined data follows from the CRC-32 and
// length of its pieces. So a save can keep the compressed pieces of a part and compress only
// those that changed.

import { Deflate } from 'fflate';

/** Compressed data that others can follow in one DEFLATE stream. */
export interface DeflatedPiece {
  readonly crc: number;
  /** Bytes before compression. */
  readonly size: number;
  readonly compressed: Uint8Array;
}

/** A ZIP entry whose compressed data is ready. */
export interface DeflatedEntry {
  readonly crc: number;
  readonly size: number;
  /** The DEFLATE stream, in order. */
  readonly compressed: readonly Uint8Array[];
}

/** The last block of a stream, with nothing in it. */
const STREAM_END = Uint8Array.of(3, 0);

const POLYNOMIAL = 0xedb88320;

const CRC_TABLE = (() => {
  const table = new Int32Array(256);
  for (let index = 0; index < 256; index += 1) {
    let value = index;
    for (let bit = 0; bit < 8; bit += 1)
      value = value & 1 ? POLYNOMIAL ^ (value >>> 1) : value >>> 1;
    table[index] = value;
  }
  return table;
})();

/** Take `data` into a running CRC-32, which starts at -1 and ends inverted. */
export function crc32Update(crc: number, data: Uint8Array): number {
  let value = crc;
  for (let index = 0; index < data.length; index += 1)
    value = CRC_TABLE[(value ^ data[index]!) & 0xff]! ^ (value >>> 8);
  return value;
}

/** The product of two polynomials modulo the CRC polynomial, bits reflected as in the CRC. */
function multiplied(a: number, b: number): number {
  let product = 0;
  for (let bit = 1 << 31; bit !== 0; bit >>>= 1) {
    if (a & bit) product ^= b;
    b = b & 1 ? (b >>> 1) ^ POLYNOMIAL : b >>> 1;
  }
  return product;
}

/** x to the power 8 * 2^n, modulo the CRC polynomial. */
const BYTE_POWERS = (() => {
  const powers: number[] = [];
  let power = 1 << 23;
  for (let at = 0; at < 32; at += 1) {
    powers.push(power);
    power = multiplied(power, power);
  }
  return powers;
})();

/** The CRC-32 of data with CRC `left`, followed by `length` bytes with CRC `right`. */
export function joinedCrc(left: number, right: number, length: number): number {
  let shifted = left;
  for (let at = 0, rest = length; rest > 0; at += 1, rest = Math.floor(rest / 2))
    if (rest % 2 === 1) shifted = multiplied(BYTE_POWERS[at]!, shifted);
  return (shifted ^ right) >>> 0;
}

export function deflatePiece(data: Uint8Array): DeflatedPiece {
  const chunks: Uint8Array[] = [];
  const stream = new Deflate((chunk) => chunks.push(chunk));
  stream.push(data);
  stream.flush(true);
  return {
    crc: ~crc32Update(-1, data) >>> 0,
    size: data.length,
    compressed: joinedBytes(chunks),
  };
}

export function entryOfPieces(pieces: readonly DeflatedPiece[]): DeflatedEntry {
  let crc = 0;
  let size = 0;
  for (const piece of pieces) {
    crc = joinedCrc(crc, piece.crc, piece.size);
    size += piece.size;
  }
  return { crc, size, compressed: [...pieces.map(({ compressed }) => compressed), STREAM_END] };
}

export function joinedBytes(chunks: readonly Uint8Array[]): Uint8Array {
  if (chunks.length === 1) return chunks[0]!;
  const out = new Uint8Array(chunks.reduce((length, chunk) => length + chunk.length, 0));
  let at = 0;
  for (const chunk of chunks) {
    out.set(chunk, at);
    at += chunk.length;
  }
  return out;
}
