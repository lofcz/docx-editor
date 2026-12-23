// What the styles and the numbering make of a paragraph, for the story index: heading, page start,
// keep with next, hidden mark, text frame, and its place in a list.
//
// A paragraph's role follows from its own properties and from the styles they name. When the
// styles part changes, most styles say what they said before. So a reader keeps, for each style
// that a paragraph used, what it says of a paragraph without properties of its own; the next
// reader compares these, and only paragraphs of a style with another answer are read again. The
// same holds for each `w:num` that a paragraph names.

import {
  numberingRootOf,
  settingsPartOf,
  stylesPartOf,
  type OoxmlElement,
  type OoxmlNode,
  type OoxmlPackage,
} from '@docx-editor.dev/core/store';
import type { ParagraphRolesOf } from '../store/story-index/document-changes.ts';
import type { ParagraphRole, ParagraphRoles } from '../store/story-index/story-facts.ts';
import { listItem, type ListItem } from '../store/story-index/list-state.ts';
import {
  effectiveStartsForNum,
  lvlRestartTriggerIlvl,
  numberLevelsOf,
  restartLevelsOfNum,
} from './list-counters.ts';
import { readNumPr } from './list-paragraph-prelude.ts';
import { withNumberingStyleLinks } from './list-resolve.ts';
import {
  buildNumberingIndex,
  resolveNumberingLevel,
  type NumberingIndex,
  type NumberingLevel,
} from './numbering-index.ts';
import { isBareSectionMark } from './section-mark-break.ts';
import { paragraphSectionNode } from './section-properties.ts';
import { rowMergePlan } from './story-paragraph-walk.ts';
import { resolveParagraphOutlineLevel } from './paragraph-outline-level.ts';
import { paragraphKeeps } from './pagination-keeps.ts';
import { paragraphBreaksBefore } from './paragraph-style.ts';
import { paragraphMarkHidden } from './hidden-paragraph-mark.ts';
import { resolveRunStyle } from './run-style.ts';
import {
  buildStyleCascadeTable,
  cascadeParagraphFormatting,
  type StyleCascadeTable,
} from './style-cascade.ts';

/** A role with the `w:numPr` it came from, which is what a style says of lists. */
interface StyleAnswer {
  readonly role: ParagraphRole;
  readonly numPr: string | null;
}

/** The properties of a paragraph that name styles, and nothing else. */
interface StyleUse {
  readonly number: number;
  /** `w:pPr` with only the style names, or undefined for a paragraph that names none. */
  readonly properties: OoxmlElement | undefined;
}

const childOf = (node: OoxmlNode | undefined, name: string): OoxmlElement | undefined => {
  if (!node || node.kind === 'textValue') return undefined;
  for (const child of node.children)
    if (child.kind !== 'textValue' && child.localName === name) return child;
  return undefined;
};
const valueOf = (node: OoxmlElement | undefined): string =>
  node?.attributes.find((attribute) => attribute.localName === 'val')?.value ?? '';

/** Small numbers for names, given once and kept. */
class Numbers {
  private readonly given = new Map<string, number>();

  of(name: string): number {
    let number = this.given.get(name);
    if (number === undefined) this.given.set(name, (number = this.given.size));
    return number;
  }
}

/** The style uses of a document. A use keeps its number while the styles change. */
class StyleUses {
  private readonly uses = new Map<string, StyleUse>();
  /** Styles and `w:num` share one row of numbers: a paragraph can depend on both. */
  private readonly numbers = new Numbers();
  readonly lists = new Numbers();
  readonly nums = new Numbers();

  /** The use of a `w:num`, whether the numbering part has it or not. */
  ofNum(numId: string): number {
    return this.numbers.of(`num ${numId}`);
  }

  /**
   * The styles that a paragraph names: its paragraph style (`w:pStyle`, ECMA-376 Part 1,
   * 17.3.1.27), and the character style of its mark (`w:rStyle`, 17.3.2.29). The two are one
   * use, because a toggle of the one can undo a toggle of the other (17.7.3).
   */
  of(properties: OoxmlElement | undefined): StyleUse {
    const style = childOf(properties, 'pStyle');
    const mark = childOf(properties, 'rPr');
    const markStyle = childOf(mark, 'rStyle');
    const key = `${valueOf(style)}\n${valueOf(markStyle)}`;
    let use = this.uses.get(key);
    if (!use) {
      const names: OoxmlNode[] = [];
      if (style) names.push(style);
      if (mark && markStyle) names.push({ ...mark, children: [markStyle] } as OoxmlElement);
      use = {
        number: this.numbers.of(`style ${key}`),
        properties:
          properties && names.length > 0
            ? ({ ...properties, children: names } as OoxmlElement)
            : undefined,
      };
      this.uses.set(key, use);
    }
    return use;
  }
}

class StyleRoles implements ParagraphRoles {
  /** By `w:pPr`: a paragraph keeps it while only its text changes. */
  private readonly known = new WeakMap<OoxmlNode, ParagraphRole>();
  /** What each use says of a paragraph without properties of its own, for uses seen so far. */
  private readonly styles = new Map<StyleUse, StyleAnswer>();
  /** What each `w:num` says, for those seen so far, by `w:numId`. */
  private readonly nums = new Map<string, string>();
  private readonly items = new Map<string, ListItem | null>();

  private table: StyleCascadeTable | undefined;
  private index: NumberingIndex | undefined;

  constructor(
    private readonly uses: StyleUses,
    private readonly pkg: OoxmlPackage
  ) {}

  /** Built for the first paragraph that is asked. */
  private get cascade(): StyleCascadeTable {
    return (this.table ??= buildStyleCascadeTable(
      stylesPartOf(this.pkg)?.root ?? null,
      undefined,
      settingsPartOf(this.pkg)?.root ?? null
    ));
  }

  private get numbering(): NumberingIndex {
    return (this.index ??= withNumberingStyleLinks(
      buildNumberingIndex(numberingRootOf(this.pkg)),
      this.cascade
    ));
  }

  of(paragraph: OoxmlElement): ParagraphRole {
    const properties = childOf(paragraph, 'pPr');
    if (!properties) return this.style(this.uses.of(undefined));
    const known = this.known.get(properties);
    if (known) return known;
    const use = this.uses.of(properties);
    // Read the style by itself as well: the next reader compares it.
    this.style(use);
    const { role } = this.read(paragraph, properties, use);
    // A paragraph that is only a section mark counts in no list (`paragraphListPrelude`), and
    // that follows from its content.
    if (role.list && paragraphSectionNode(paragraph))
      return isBareSectionMark(paragraph) ? { ...role, list: null } : role;
    this.known.set(properties, role);
    return role;
  }

  changedSince(earlier: ParagraphRoles): ReadonlySet<number> | null {
    if (!(earlier instanceof StyleRoles) || earlier.uses !== this.uses) return null;
    const changed = new Set<number>();
    for (const [numId, said] of earlier.nums)
      if (this.num(numId) !== said) changed.add(this.uses.ofNum(numId));
    for (const [use, { role, numPr }] of earlier.styles) {
      this.style(use);
      const { role: now, numPr: nowNumPr } = this.styles.get(use)!;
      if (
        now.heading !== role.heading ||
        now.startsPage !== role.startsPage ||
        now.keepsNext !== role.keepsNext ||
        now.hidden !== role.hidden ||
        now.frame !== role.frame ||
        nowNumPr !== numPr
      )
        changed.add(use.number);
    }
    return changed;
  }

  private style(use: StyleUse): ParagraphRole {
    let known = this.styles.get(use);
    if (!known) {
      known = this.read(undefined, use.properties, use);
      this.styles.set(use, known);
    }
    return known.role;
  }

  private read(
    paragraph: OoxmlElement | undefined,
    properties: OoxmlElement | undefined,
    use: StyleUse
  ): StyleAnswer {
    const cascaded = cascadeParagraphFormatting(this.cascade, properties);
    const stated = cascaded.paragraphProperties;
    const numPr = readNumPr(cascaded.paragraphPropertyNodes);
    const role: ParagraphRole = {
      heading: resolveParagraphOutlineLevel(stated, this.cascade, cascaded.styleId) !== null,
      startsPage: paragraphBreaksBefore(stated),
      keepsNext: paragraphKeeps(stated).keepNext,
      hidden:
        (paragraph !== undefined && paragraphMarkHidden(paragraph)) ||
        resolveRunStyle(cascaded.markRunProperties).hidden === true,
      frame: stated.some(({ localName }) => localName === 'framePr'),
      list: numPr && this.item(numPr.numId, numPr.ilvl),
      uses: numPr ? [use.number, this.uses.ofNum(numPr.numId)] : [use.number],
    };
    return { role, numPr: numPr && `${numPr.numId} ${numPr.ilvl}` };
  }

  /** One item for all paragraphs of a `w:num` and level; null when the numbering has none. */
  private item(numId: string, level: number): ListItem | null {
    const key = `${numId} ${level}`;
    let item = this.items.get(key);
    if (item === undefined) {
      this.num(numId);
      const resolved = resolveNumberingLevel(this.numbering, numId, level);
      const levels = numberLevelsOf(this.numbering, numId);
      item =
        resolved &&
        listItem({
          list: this.uses.lists.of(resolved.abstractNumId),
          level,
          starts: effectiveStartsForNum(this.numbering, numId),
          restartsDeeper: (deeper) => {
            const trigger = levels[deeper] && restartTrigger(deeper, levels[deeper]);
            return trigger !== null && level <= trigger;
          },
          restarts: restartLevelsOfNum(this.numbering, numId)?.has(level)
            ? this.uses.nums.of(numId)
            : null,
        });
      this.items.set(key, item);
    }
    return item;
  }

  /** What the counters read of a `w:num`, as one string; empty when the numbering has none. */
  private num(numId: string): string {
    let said = this.nums.get(numId);
    if (said === undefined) {
      const levels = numberLevelsOf(this.numbering, numId);
      said = levels.some((level) => level)
        ? JSON.stringify([
            this.numbering.nums.get(numId)?.abstractNumId,
            effectiveStartsForNum(this.numbering, numId),
            [...(restartLevelsOfNum(this.numbering, numId) ?? [])],
            levels.map((level, at) => level && restartTrigger(at, level)),
          ])
        : '';
      this.nums.set(numId, said);
    }
    return said;
  }

  continuedCells(row: OoxmlElement, above: OoxmlNode | null | undefined): ReadonlySet<string> {
    const { cells } = rowMergePlan(row);
    if (above === null || !cells.some(({ continues }) => continues)) return NO_CELLS;
    const merged =
      above === undefined || above.kind === 'textValue' ? null : rowMergePlan(above).merged;
    return new Set(
      cells
        .filter(({ continues, column }) => continues && (!merged || merged.has(column)))
        .map(({ cell }) => cell.id)
    );
  }
}

const NO_CELLS: ReadonlySet<string> = new Set();
/** The highest level whose items make `level` start again, or null (`w:lvlRestart`, 17.9.10). */
const restartTrigger = (level: number, { lvlRestart }: NumberingLevel): number | null =>
  lvlRestartTriggerIlvl(level, lvlRestart);

/** Reads the roles of one document's paragraphs, version after version of its styles. */
export function createParagraphRoles(): ParagraphRolesOf {
  const uses = new StyleUses();
  return (pkg) => new StyleRoles(uses, pkg);
}
