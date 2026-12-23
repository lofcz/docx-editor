// The footnotes of the page being filled.
//
// A line with a reference stands on a page when the first part of each of its notes fits below
// the text. The rest of a note goes on by the page's end token, and then the text ends at the
// reference. The state only moves one way: notes are added, and the text ends higher up. So a
// page needs no result of an earlier attempt, and the pages after it are not looked at.

import type { NoteReference } from '../../boxes/block-box.ts';
import type { NoteBox, NotePiece } from '../../boxes/note-boxes.ts';
import { MIN_FOOTNOTE_BODY_BAND_PT, noteColumnBudgetPt } from '../../note-body-band.ts';
import type { CarriedNote } from '../flow-token.ts';
import type { PlacedNote, PlacedNotes } from '../page-filler.ts';
import { PageFaultError } from './page-fault.ts';
import type { ColumnFill, NoteRoom, ReferencePlace } from './page-parts.ts';

/** Least lines of a note below a table row, so that the row stays with its reference. */
const ROW_NOTE_LINES = 2;
const SAME_HEIGHT = 0.001;

/** What the footnotes of one page are measured with. */
export interface PageNotes {
  /** The height of the page's text area. */
  readonly height: number;
  /** Text runs down one column, so a note that goes on can end the text at its reference. */
  readonly oneColumn: boolean;
  readonly beneathText: boolean;
  /** Heights with the spacing around the rule (`w:separator`, ECMA-376 Part 1, 17.11.23). */
  readonly separators: Readonly<Record<PlacedNotes['separator'], number>>;
  /** The space after its last paragraph, which is part of its height. */
  readonly separatorSpaceAfter: Readonly<Record<PlacedNotes['separator'], number>>;
  /** Spaces between paragraphs add up instead of taking the larger one. */
  readonly spacesAddUp: boolean;
  /** What the separator needs below a table beside the text, which ends in a rule of this width. */
  separatorBelowTable(kind: PlacedNotes['separator'], closingRule: number): number;
  /** The separator above notes that go on from an earlier page. It depends on the mode. */
  readonly carriedSeparator: PlacedNotes['separator'];
  /** The height of the continuation notice, or 0. In older modes every page keeps its room. */
  readonly notice: number;
  readonly keepsNoticeRoom: boolean;
  /** A row that is taller than a page stays whole (compatibility modes below 15). */
  readonly tallRowsStay: boolean;
  /**
   * The footnote of a reference that has `before` notes above it on the page. Null when the note
   * stands elsewhere: an endnote, a footnote at the end of its section, or a missing one.
   */
  footnote(reference: NoteReference, before: number): NoteBox | null;
  carried(note: CarriedNote): NoteBox;
}

interface Piece extends NotePiece {
  readonly scope: string;
  readonly opened: boolean;
  /** How far it reaches up into the space after what stands above it. */
  readonly lift: number;
  /** The space after its last paragraph, 0 where the note goes on. */
  readonly spaceAfter: number;
}

interface NoteState {
  readonly separator: PlacedNotes['separator'];
  readonly pieces: readonly Piece[];
  /** The height of the pieces, one below the other. */
  readonly height: number;
  readonly notice: number;
  /** Notes that go on or open on the next page, in order. */
  readonly rest: readonly CarriedNote[];
  /**
   * Those of `rest` that a later note may pass: a table beside the text cites them, in a row with
   * no room below it for a line. Any other note keeps the ones after it waiting too.
   */
  readonly passed?: ReadonlySet<string>;
  readonly bottom: number;
  readonly cites: boolean;
  /** Where the text of the page ends, for the bottom margin and with the spacing below it. */
  readonly fit: number;
  readonly flow: number;
  /** Below the last table rows. */
  readonly rows: number;
  /** The notes stand over a row that is taller than the page. */
  readonly isOverText?: true;
  /**
   * The first note that took room which an earlier column of the page already holds text in, and
   * where the columns have to end for it.
   */
  readonly crossing?: { readonly note: string; readonly bottom: number };
}

const pieceOf = (box: NoteBox, piece: NotePiece, lift: number, opened: boolean): Piece => ({
  ...piece,
  ...{ scope: box.scope, opened, lift, spaceAfter: piece.ends ? box.spaceAfter : 0 },
});

const goesOn = ({ pieces, rest }: Pick<NoteState, 'pieces' | 'rest'>): boolean =>
  rest.some((note) => pieces.some(({ scope }) => scope === note.scope));
const holdingBack = ({ rest, passed }: Pick<NoteState, 'rest' | 'passed'>): number =>
  passed ? rest.filter(({ scope }) => !passed.has(scope)).length : rest.length;

export class FootnoteRoom implements NoteRoom {
  private readonly first: NoteState;
  private state: NoteState;
  /** Set when the page has to be filled again with less text. */
  refill: number | null = null;

  constructor(
    private readonly notes: PageNotes,
    private readonly start: readonly CarriedNote[],
    /** Where the text has to end, from an earlier attempt at the same page. */
    private readonly limit: number,
    /** Notes that this page cannot hold beside its columns. Their lines open the next one. */
    private readonly refused: ReadonlySet<string> = new Set(),
    /** Notes from earlier pages take only what the text leaves. */
    textIsFirst = false
  ) {
    // While text is left, a page keeps a band for it beside notes that go on.
    const separator = notes.separators[notes.carriedSeparator];
    this.first = this.carry(start, textIsFirst ? 0 : noteColumnBudgetPt(notes.height, separator));
    this.state = this.first;
  }

  get bottom(): number {
    return this.state.bottom;
  }

  /** The notes from earlier pages do not end on this one. */
  get goesOn(): boolean {
    return this.first.rest.length > 0;
  }

  get cites(): boolean {
    return this.state.cites;
  }

  admit(references: readonly NoteReference[], place: ReferencePlace): 'stay' | 'move' {
    let next = this.state;
    const boxes: NoteBox[] = [];
    for (const reference of references) {
      const before = next.pieces.length + next.rest.length - this.start.length;
      const box = this.notes.footnote(reference, before);
      if (!box) continue;
      if (place.movable && this.refused.has(box.scope)) return 'move';
      const added = this.add(next, box, place);
      if (!added) return 'move';
      next = { ...added, cites: true };
      boxes.push(box);
    }
    if (boxes.length > 1 && this.isBetterNext(next, boxes, place)) return 'move';
    // Notes of a later column leave the whole box of this line free, and not only its ink.
    this.state =
      boxes.length > 0 && !this.notes.oneColumn && !place.overflows
        ? { ...next, fit: Math.max(next.fit, Math.min(place.bottom, this.notes.height)) }
        : next;
    return 'stay';
  }

  /** A note of the line has no part on this page, and the next one holds all of them whole. */
  private isBetterNext(
    state: NoteState,
    boxes: readonly NoteBox[],
    place: ReferencePlace
  ): boolean {
    const { separators, notice, keepsNoticeRoom } = this.notes;
    const waits = state.rest.some(
      ({ scope, at, opened }) => !at && !opened && boxes.some((box) => box.scope === scope)
    );
    const taken = separators[state.separator] + (keepsNoticeRoom ? notice : 0);
    const height = boxes.reduce(
      (sum, box, at) =>
        sum + box.height - (at > 0 ? this.shared(boxes[at - 1]!.spaceAfter, box, null) : 0),
      0
    );
    return waits && this.canMove(place) && this.fitsNextPage(height, place, taken);
  }

  /** A line that is not held by the lines above it, with text of the page before it. */
  private canMove({ movable, isPair, top }: ReferencePlace): boolean {
    return movable && !isPair && top >= MIN_FOOTNOTE_BODY_BAND_PT;
  }

  mark(): unknown {
    return this.state;
  }

  reset(mark: unknown): void {
    this.state = mark as NoteState;
  }

  textEnds(fit: number, flow: number, rows: number): void {
    const { state } = this;
    this.state = {
      ...state,
      fit: Math.max(state.fit, fit),
      flow: Math.max(state.flow, flow),
      rows: Math.max(state.rows, rows),
    };
  }

  refillAbove(limit: number): void {
    this.refill = limit;
  }

  /** Set when less text in every column gives a note of a later one its room (`NoteState`). */
  get crossing(): NoteState['crossing'] | null {
    const { crossing } = this.state;
    // Text that no page has more room for stands over the notes.
    return crossing && crossing.bottom < this.limit - SAME_HEIGHT ? crossing : null;
  }

  holds(note: string): boolean {
    const { pieces, rest } = this.state;
    return pieces.some(({ scope }) => scope === note) || rest.some(({ scope }) => scope === note);
  }

  /**
   * A row that stays whole ends below the notes from earlier pages and leaves no room for them.
   * They wait, and must not take the room of the page either.
   */
  get leavesNoRoom(): boolean {
    return this.textIsOverCarried() && this.beside().pieces.length === 0;
  }

  /** The notes from earlier pages, and those that wait behind them, in what the text left. */
  private beside(): NoteState {
    const { state, first } = this;
    const waiting = state.rest.slice(first.rest.length);
    const { height, separators } = this.notes;
    const room = height - Math.max(state.fit, state.rows) - separators[state.separator];
    return this.carry([...this.start, ...waiting], Math.max(0, room));
  }

  close(): { readonly placed: PlacedNotes | null; readonly rest: readonly CarriedNote[] } {
    const { height, separators, beneathText } = this.notes;
    let { state } = this;
    const { fit, flow } = state;
    // The text took what it needs, and notes that wait take all that is left.
    if (this.first.rest.length > 0 || this.textIsOverCarried()) state = this.beside();
    const { pieces, rest, separator } = state;
    if (pieces.length === 0) return { placed: null, rest };
    const total = separators[separator] + state.height + state.notice;
    const foot = height - total;
    const top = state.isOverText ? foot : Math.max(fit, beneathText ? Math.min(flow, foot) : foot);
    let y = top + separators[separator];
    const placed = pieces.map(({ scope, from, to, opened, height: own, lift }): PlacedNote => {
      const piece = { scope, from, to, opened, y: y - lift, height: own };
      y += own - lift;
      return piece;
    });
    return {
      placed: { separator, top, height: total, notice: goesOn(state), pieces: placed },
      rest,
    };
  }

  /** The text ends below the band that notes from earlier pages left to it. */
  private textIsOverCarried(): boolean {
    const { pieces, fit, rows } = this.state;
    const carried = this.first.pieces.length;
    return (
      carried > 0 &&
      pieces.length === carried &&
      Math.max(fit, rows) > this.first.bottom + SAME_HEIGHT
    );
  }

  /** The notes that wait for this page, in order, in `room` below the separator. */
  private carry(notes: readonly CarriedNote[], room: number): NoteState {
    const { height, carriedSeparator: kind, separators, notice, keepsNoticeRoom } = this.notes;
    const separator = notes.length > 0 ? kind : 'separator';
    const none: NoteState = {
      separator,
      pieces: [],
      height: 0,
      notice: 0,
      rest: notes,
      bottom: Math.min(height, this.limit),
      cites: false,
      fit: 0,
      flow: 0,
      rows: 0,
    };
    if (notes.length === 0) return none;
    const whole = height - separators[separator];
    const attempt = (kept: number): NoteState => {
      const pieces: Piece[] = [];
      const rest: CarriedNote[] = [];
      let used = 0;
      for (const note of notes) {
        if (rest.length > 0) {
          rest.push(note);
          continue;
        }
        const box = this.notes.carried(note);
        const lift = this.lift({ separator, pieces }, box, note.at);
        const piece = box.take(note.at, room - kept - used + lift, whole - kept);
        if (piece.lines > 0) {
          pieces.push(pieceOf(box, piece, lift, note.opened));
          used += piece.height - lift;
        }
        if (!piece.ends)
          rest.push({ ...note, at: piece.to, opened: note.opened || piece.lines > 0 });
      }
      return this.stateOf({ ...none, pieces, height: used, notice: kept, rest });
    };
    const plain = keepsNoticeRoom ? null : attempt(0);
    if (notice === 0 || (plain && !goesOn(plain))) return plain ?? attempt(0);
    // The room of the notice must not leave a page without any note.
    const noticed = attempt(notice);
    if (noticed.pieces.length > 0 || noticed.rest.length === 0) return noticed;
    return plain ?? attempt(0);
  }

  /**
   * The notes of a page follow each other like the paragraphs of a text: between two of them stands
   * the larger of the space after the one and the space before the other (17.3.1.33).
   */
  private lift(
    { separator, pieces }: Pick<NoteState, 'separator' | 'pieces'>,
    box: NoteBox,
    from: NotePiece['from']
  ): number {
    const above = pieces[pieces.length - 1];
    return this.shared(
      above ? above.spaceAfter : this.notes.separatorSpaceAfter[separator],
      box,
      from
    );
  }

  private shared(spaceAfter: number, box: NoteBox, from: NotePiece['from']): number {
    return from || this.notes.spacesAddUp ? 0 : Math.min(spaceAfter, box.spaceBefore);
  }

  /** The state with the notes' height taken from the text. */
  private stateOf(state: NoteState): NoteState {
    const { height, separators } = this.notes;
    if (state.pieces.length === 0) return state;
    const taken = height - (separators[state.separator] + state.height + state.notice);
    const bottom = Math.min(state.bottom, taken);
    // While a column is filled, `fit` tells of the columns before it.
    const crosses = !state.crossing && bottom < state.fit - SAME_HEIGHT;
    const note = state.pieces[state.pieces.length - 1]!.scope;
    return { ...state, bottom, ...(crosses ? { crossing: { note, bottom } } : {}) };
  }

  /** One more note, below a line that stands at `place`. Null: the line opens the next page. */
  private add(state: NoteState, box: NoteBox, place: ReferencePlace): NoteState | null {
    const { height, oneColumn, separators, keepsNoticeRoom } = this.notes;
    if (place.overflows && this.notes.tallRowsStay) return this.overRow(state, box);
    const separator =
      place.closingRule === undefined
        ? separators[state.separator]
        : this.notes.separatorBelowTable(state.separator, place.closingRule);
    const kept = keepsNoticeRoom ? this.notes.notice : state.notice;
    const floor = Math.max(MIN_FOOTNOTE_BODY_BAND_PT, Math.min(place.bottom, height));
    const lift = this.lift(state, box, null);
    const below = (from: number, notice: number): number =>
      height - from - separator - notice - state.height + lift;
    const waits = holdingBack(state) > 0;
    const added = (piece: NotePiece, notice: number): NoteState =>
      this.stateOf({
        ...state,
        pieces: [...state.pieces, pieceOf(box, piece, lift, false)],
        height: state.height + piece.height - lift,
        notice,
      });
    if (!waits && box.height <= below(floor, kept) + SAME_HEIGHT)
      return added(box.take(null, box.height, box.height), kept);

    const split = waits ? null : this.split(box, place, floor, state.fit, below);
    // A note that goes on from this line or one above it has ended the text of the page.
    const isLeast = holdingBack(state) > this.first.rest.length;
    const holds = ({ goesWith }: ReferencePlace): boolean =>
      goesWith === undefined || box.height <= this.roomBelow(goesWith, separator + kept);
    if (!isLeast && this.canMove(place) && holds(place)) {
      // The next page offers the first line of the note, if it holds the whole note or not.
      if (!split) return null;
      const enough = place.isRow
        ? split.piece.lines >= ROW_NOTE_LINES
        : split.notice < kept
          ? false
          : split.piece.ends
            ? box.height <= below(place.fit, split.notice) + SAME_HEIGHT
            : oneColumn && box.opensByLine;
      if (!enough && this.fitsNextPage(box.height, place, separator + kept)) return null;
    }
    const next = { scope: box.scope, node: box.node };
    if (!split) {
      const rest = [...state.rest, { ...next, at: null, opened: false }];
      const passed = place.isAside && !waits ? new Set(state.passed).add(box.scope) : state.passed;
      return { ...state, rest, ...(passed ? { passed } : {}) };
    }
    const { piece, notice, end } = split;
    if (piece.ends) return added(piece, notice);
    const goes = {
      ...added(piece, notice),
      rest: [...state.rest, { ...next, at: piece.to, opened: true }],
    };
    return oneColumn ? { ...goes, bottom: Math.min(state.bottom, end) } : goes;
  }

  /**
   * A note of a row that runs past the bottom margin. No page can make
   * room below such a row, so its notes take none from the text.
   */
  private overRow(state: NoteState, box: NoteBox): NoteState {
    const waits = { scope: box.scope, node: box.node };
    const piece = box.take(null, box.firstLine, box.firstLine);
    if (state.pieces.length > 0 || state.rest.length > 0 || piece.lines === 0)
      return { ...state, rest: [...state.rest, { ...waits, at: null, opened: false }] };
    const lift = this.lift(state, box, null);
    return {
      ...state,
      pieces: [pieceOf(box, piece, lift, false)],
      height: piece.height - lift,
      rest: piece.ends ? [] : [{ ...waits, at: piece.to, opened: true }],
      isOverText: true,
    };
  }

  /**
   * The lines that a note can open with below the text that has to stay, or null. At the top of a
   * page the note comes before the lines that keep with its own, because no page has more room.
   * Beside other columns it first takes the room below their text (`columns`).
   */
  private split(
    box: NoteBox,
    { opening, isRow, movable }: ReferencePlace,
    floor: number,
    columns: number,
    below: (from: number, notice: number) => number
  ): { readonly piece: NotePiece; readonly notice: number; readonly end: number } | null {
    const { height, separators, notice, oneColumn } = this.notes;
    const least = Math.max(floor, oneColumn && !isRow ? opening : columns);
    const mayTake = least > floor && (!oneColumn || !movable);
    for (const from of mayTake ? [least, floor] : [least])
      for (const kept of notice > 0 ? [notice, 0] : [0]) {
        const whole = height - separators.separator - kept;
        const piece = box.take(null, Math.max(0, below(from, kept)), whole);
        if (piece.lines > 0) return { piece, notice: kept, end: from };
      }
    return null;
  }

  /** Whether the next page can hold notes whole, with the part of the block above their line. */
  private fitsNextPage(
    notes: number,
    { bottom, blockTop }: ReferencePlace,
    taken: number
  ): boolean {
    return notes <= this.roomBelow(bottom - blockTop, taken);
  }

  /** The room for notes on a new page below `text`, beside what else they take. */
  private roomBelow(text: number, taken: number): number {
    return noteColumnBudgetPt(this.notes.height, taken) - text + SAME_HEIGHT;
  }
}

/** Notes from earlier pages leave no room beside them, except the band that a page keeps for text. */
export const notesFillPage = (notes: PageNotes, start: readonly CarriedNote[]): boolean =>
  start.length > 0 && new FootnoteRoom(notes, start, notes.height).goesOn;

/** Text of a page and its notes. */
export interface PageWithNotes<Text> {
  readonly text: Text;
  readonly placed: PlacedNotes | null;
  readonly rest: readonly CarriedNote[];
}

/**
 * Fills a page whose text shares it with footnotes. `fill` runs the text; it runs again only when
 * a note took the room of a block that keeps with a block above it, or of text in an earlier
 * column. Each time the text has less room, or one more note goes to the next page, so it ends.
 */
export function fillBesideNotes<Text extends { readonly why: ColumnFill['why'] }>(
  notes: PageNotes,
  start: readonly CarriedNote[],
  fill: (room: NoteRoom) => Text
): PageWithNotes<Text> {
  const refused = new Set<string>();
  let textIsFirst = false;
  let limit = notes.height;
  let crossing: NoteState['crossing'] | null = null;
  for (;;) {
    const room = new FootnoteRoom(notes, start, limit, refused, textIsFirst);
    const text = fill(room);
    if (text.why === 'refill') {
      // A float can ask for it too: the page then starts with that float in its place.
      if (room.refill === null) continue;
      if (room.refill >= limit)
        throw new PageFaultError(
          'notes-ask-again',
          'Notes ask for a page again only with less text.'
        );
      limit = room.refill;
      continue;
    }
    if (crossing && !refused.has(crossing.note) && !room.holds(crossing.note)) {
      // Shorter columns sent the line of that note on, so they need not be shorter for it.
      refused.add(crossing.note);
      limit = notes.height;
      crossing = null;
      continue;
    }
    if (!textIsFirst && room.leavesNoRoom) {
      textIsFirst = true;
      limit = notes.height;
      crossing = null;
      continue;
    }
    if (!room.crossing) return { text, ...room.close() };
    crossing = room.crossing;
    limit = crossing.bottom;
  }
}
