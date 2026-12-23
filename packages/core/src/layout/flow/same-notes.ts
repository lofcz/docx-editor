// Whether the notes of two versions of a document are laid out alike.

import type { OoxmlElement, OoxmlNode, OoxmlPart } from '@docx-editor.dev/core/store';
import { W14_NAMESPACE_URI } from '../../store/package/ooxml-shared.ts';
import type { NotesLayoutInput } from '../note-layout-input.ts';
import type { NoteMarkContext } from '../note-projection.ts';
import type { PageRefHit } from '../note-ref-hit.ts';

/** The names of a paragraph (`w14:paraId`, `w14:textId`): the store gives them on a first edit. */
const namesParagraph = ({ namespaceUri, localName }: OoxmlElement['attributes'][number]): boolean =>
  namespaceUri === W14_NAMESPACE_URI && (localName === 'paraId' || localName === 'textId');

const attributesOf = ({ attributes }: OoxmlElement): OoxmlElement['attributes'] =>
  attributes.filter((attribute) => !namesParagraph(attribute));

function sameButNames(left: OoxmlNode, right: OoxmlNode): boolean {
  if (left === right) return true;
  if (left.id !== right.id || left.kind !== right.kind) return false;
  if (left.kind === 'textValue' || right.kind === 'textValue')
    return left.kind === 'textValue' && right.kind === 'textValue' && left.value === right.value;
  if (left.localName !== right.localName || left.namespaceUri !== right.namespaceUri) return false;
  if (left.children.length !== right.children.length) return false;
  if (left.attributes !== right.attributes) {
    const own = attributesOf(left);
    const other = attributesOf(right);
    const same = own.every((attribute, at) => {
      const { namespaceUri, localName, value } = other[at] ?? {};
      return (
        attribute.namespaceUri === namespaceUri &&
        attribute.localName === localName &&
        attribute.value === value
      );
    });
    if (own.length !== other.length || !same) return false;
  }
  return left.children.every((child, at) => sameButNames(child, right.children[at]!));
}

const samePart = (left: OoxmlPart | null, right: OoxmlPart | null): boolean =>
  left === right || (!!left && !!right && sameButNames(left.root, right.root));

/** Whether two lists of references give each note the same place in the numbering. */
export const sameReferences = (
  left: readonly PageRefHit[],
  right: readonly PageRefHit[]
): boolean =>
  left.length === right.length &&
  left.every((one, at) => {
    const other = right[at]!;
    return (
      one.nodeId === other.nodeId &&
      one.noteId === other.noteId &&
      one.noteKind === other.noteKind &&
      one.sectionIndex === other.sectionIndex &&
      one.customMarkFollows === other.customMarkFollows
    );
  });

type Marks = NoteMarkContext['marks'];
const sameList = (left: Marks = new Map(), right: Marks = new Map()): boolean => {
  const others = right.entries();
  return (
    left.size === right.size &&
    [...left].every(([name, mark]) => {
      const [otherName, otherMark] = others.next().value!;
      return name === otherName && mark === otherMark;
    })
  );
};

/** Whether the notes of a document show the same numbers. */
export const sameMarks = (left: NoteMarkContext, right: NoteMarkContext): boolean =>
  left.reservedMarkText === right.reservedMarkText &&
  sameList(left.marks, right.marks) &&
  sameList(left.repeats, right.repeats);

/** Short data that is read from the document for every version. */
const PROPERTIES: ReadonlySet<string> = new Set<keyof NotesLayoutInput>([
  'listedSpecialFootnoteIds',
  'footnotePropsBySection',
  'endnotePropsBySection',
  'documentFootnoteProps',
  'documentEndnoteProps',
  'documentProperties',
  'lineGridPitchBySection',
]);

/**
 * Whether two inputs say the same of the notes. Many of their values are new objects in every
 * version, and new notes would fill all pages again that hold one.
 */
export function sameNotesInput(left: NotesLayoutInput, right: NotesLayoutInput): boolean {
  const [before, after] = [Object.entries(left), right as unknown as Record<string, unknown>];
  const same = (key: string, value: unknown): boolean => {
    const other = after[key];
    if (typeof value === 'function' || Object.is(value, other)) return true;
    // `producer` names what measures, as it does for the text.
    if (key === 'measurer') return true;
    if (key === 'footnotesPart') return samePart(left.footnotesPart, right.footnotesPart);
    if (key === 'endnotesPart') return samePart(left.endnotesPart, right.endnotesPart);
    // What the fields inside the notes show. Those of the text do not count here.
    if (key === 'refFields')
      return (
        left.refFields?.notesToken !== undefined &&
        left.refFields.notesToken === right.refFields?.notesToken
      );
    return PROPERTIES.has(key) && JSON.stringify(value) === JSON.stringify(other);
  };
  return (
    before.length === Object.keys(right).length && before.every(([key, value]) => same(key, value))
  );
}
