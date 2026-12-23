// A part as the save writes it, in steps, so a long part is never one long task.
//
// The serializer walks the part and hands out its paragraphs and table rows instead of writing
// them. What is left is a short list: the markup around the blocks, and the blocks in order.
//
// The save cuts this list into pieces, compresses each piece by itself and keeps the result
// (`deflate-pieces.ts`). The next save compares the blocks of a piece by identity and writes
// only the pieces with another block in them. A block ends a piece when a hash of its own markup
// says so, so an edit moves no cut but those beside it, and the file follows from the document
// alone: a first save writes the bytes of a later one.

import { projectCompletedRunOrigins } from '../store/completed-run-origin-export.ts';
import {
  deflatePiece,
  entryOfPieces,
  joinedBytes,
  type DeflatedEntry,
  type DeflatedPiece,
} from './deflate-pieces.ts';
import {
  serializationContext,
  type BlockContext,
  type MemoizedBlock,
} from './ooxml-serialize-cache.ts';
import { collectPrefixNeeds } from './ooxml-serialize-namespaces.ts';
import {
  controlledPrefixesFor,
  rootSerializationScope,
  serializeNode,
  type ControlledPrefixes,
} from './ooxml-serialize.ts';
import type { OoxmlElement, OoxmlPart } from './ooxml-tree.ts';

type Bindings = ReadonlyMap<string, string>;

/** A block of the part, and the scope to write it in. */
interface PlacedBlock {
  readonly node: MemoizedBlock;
  readonly bindings: Bindings;
  readonly preserve: boolean;
}

/** Markup around the blocks, or a block. */
type PartItem = string | PlacedBlock;

function* itemsOf(
  part: OoxmlPart
): Generator<void, { readonly items: readonly PartItem[]; readonly prefixes: ControlledPrefixes }> {
  const prefixes = controlledPrefixesFor(part.root, yield* collectPrefixNeeds(part.root));
  const { rootBindings, declarations } = rootSerializationScope(prefixes);
  const items: PartItem[] = [];
  const around: string[] = [];
  const flush = (): void => {
    if (around.length > 0) items.push(around.splice(0).join(''));
  };
  serializeNode(
    part.root,
    prefixes,
    rootBindings,
    false,
    declarations,
    around,
    (node, bindings, preserve) => {
      flush();
      items.push({ node, bindings, preserve });
    }
  );
  flush();
  yield;
  return { items, prefixes };
}

function markupOf({ node, bindings, preserve }: PlacedBlock, prefixes: ControlledPrefixes): string {
  const out: string[] = [];
  serializeNode(node, prefixes, bindings, preserve, '', out);
  return out.join('');
}

const encoder = new TextEncoder();
/** Markup encoded per step. */
const ENCODED_LENGTH = 256 * 1024;

/**
 * {@link serializeOoxmlPart} as UTF-8, yielding between paragraphs and table rows.
 *
 * @internal
 */
export function* serializeOoxmlPartSteps(part: OoxmlPart): Generator<void, Uint8Array> {
  const { items, prefixes } = yield* itemsOf(projectCompletedRunOrigins(part));
  const chunks: Uint8Array[] = [];
  let text: string[] = [];
  let length = 0;
  for (const item of items) {
    const markup = typeof item === 'string' ? item : markupOf(item, prefixes);
    text.push(markup);
    length += markup.length;
    if (length >= ENCODED_LENGTH) {
      chunks.push(encoder.encode(text.join('')));
      text = [];
      length = 0;
    }
    if (typeof item !== 'string') yield;
  }
  chunks.push(encoder.encode(text.join('')));
  return joinedBytes(chunks);
}

/** A piece has at least this much markup, in UTF-16 units, and ends after the first block past the most. */
const LEAST_PIECE = 16 * 1024;
const MOST_PIECE = 128 * 1024;
/** Past the least, a piece ends after about this much more. */
const PIECE_SPAN = 48 * 1024;

/** What the save remembers of a block instead of its markup. */
interface BlockMark {
  readonly context: BlockContext;
  readonly length: number;
  /** A number from 0 to {@link PIECE_SPAN} that follows from the markup. */
  readonly hash: number;
}

interface KeptPiece extends DeflatedPiece {
  /** The markup around the blocks, and the mark of each block. A mark belongs to one block. */
  readonly parts: readonly (string | BlockMark)[];
}

/** Parts of one piece, by root. A longer part finds its pieces by their blocks. */
const small = new WeakMap<OoxmlElement, DeflatedEntry>();
const marks = new WeakMap<MemoizedBlock, BlockMark>();
/** By the first block of the piece. */
const pieces = new WeakMap<MemoizedBlock, KeptPiece>();

function markOf(context: BlockContext, markup: string): BlockMark {
  let hash = 0x811c9dc5;
  for (let at = 0; at < markup.length; at += 1)
    hash = Math.imul(hash ^ markup.charCodeAt(at), 0x01000193);
  // The low bits of this hash follow from the low bits of the text alone.
  hash = Math.imul(hash ^ (hash >>> 15), 0x2c1b3c6d);
  return { context, length: markup.length, hash: ((hash ^ (hash >>> 12)) >>> 0) % PIECE_SPAN };
}

const sameParts = (a: KeptPiece['parts'], b: KeptPiece['parts']): boolean =>
  a.length === b.length && a.every((part, at) => part === b[at]);

/**
 * A part as a compressed ZIP entry, yielding between blocks and pieces. The content is that of
 * {@link serializeOoxmlPart}.
 *
 * @internal
 */
export function* deflateOoxmlPartSteps(part: OoxmlPart): Generator<void, DeflatedEntry> {
  const known = small.get(part.root);
  if (known) return known;
  const { items, prefixes } = yield* itemsOf(projectCompletedRunOrigins(part));
  const written: DeflatedPiece[] = [];
  // The scope is the same object for all blocks in a row under one parent.
  let scope: { bindings: Bindings; preserve: boolean; context: BlockContext } | null = null;
  const contextOf = ({ bindings, preserve }: PlacedBlock): BlockContext => {
    if (scope?.bindings !== bindings || scope.preserve !== preserve)
      scope = {
        bindings,
        preserve,
        context: serializationContext(prefixes.key, bindings, preserve),
      };
    return scope.context;
  };

  let from = 0;
  let length = 0;
  let parts: (string | BlockMark)[] = [];
  /** Markup of this save, by the place of its item. */
  let fresh = new Map<number, string>();
  for (let at = 0; at < items.length; at += 1) {
    const item = items[at]!;
    let ends = at === items.length - 1;
    if (typeof item === 'string') {
      parts.push(item);
      length += item.length;
    } else {
      const context = contextOf(item);
      let mark = marks.get(item.node);
      if (mark?.context !== context) {
        const markup = markupOf(item, prefixes);
        mark = markOf(context, markup);
        marks.set(item.node, mark);
        fresh.set(at, markup);
        yield;
      }
      parts.push(mark);
      length += mark.length;
      ends ||= length >= MOST_PIECE || (length >= LEAST_PIECE && mark.hash < mark.length);
    }
    if (!ends) continue;
    const first = items.slice(from, at + 1).find((placed) => typeof placed !== 'string');
    let piece = first && pieces.get(first.node);
    if (!piece || !sameParts(piece.parts, parts)) {
      const markup = items
        .slice(from, at + 1)
        .map((placed, index) =>
          typeof placed === 'string'
            ? placed
            : (fresh.get(from + index) ?? markupOf(placed, prefixes))
        );
      piece = { ...deflatePiece(encoder.encode(markup.join(''))), parts };
      if (first) pieces.set(first.node, piece);
      yield;
    }
    written.push(piece);
    from = at + 1;
    length = 0;
    parts = [];
    fresh = new Map();
  }
  const entry = entryOfPieces(written);
  if (written.length === 1) small.set(part.root, entry);
  return entry;
}
