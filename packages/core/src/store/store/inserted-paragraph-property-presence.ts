import type { OoxmlElement, OoxmlNode } from '../package/ooxml-tree.ts';

export const INSERTED_PARAGRAPH_PROPERTY_NS =
  'urn:docx-editor:inserted-paragraph-property-presence:1';
/** Bound on the mark itself, so the name is fixed and equal edits write equal documents. */
const PREFIX = 'paragraphOrigin';

/** Retain only source container presence, never formatting or document text. */
export function withInsertedParagraphPropertyPresence(
  mark: OoxmlElement,
  properties: OoxmlNode | undefined,
  runProperties: OoxmlNode | undefined
): OoxmlElement {
  if (!properties) return withPropertyPresence(mark, 'absent pPr');
  return withPropertyPresence(mark, runProperties ? 'pPr rPr' : 'pPr');
}

/** A structural insertion keeps the holders its direct native command already created. */
export function withInsertedTablePropertyPresence(
  mark: OoxmlElement,
  kind: 'trPr' | 'tcPr'
): OoxmlElement {
  return withPropertyPresence(mark, kind);
}

function withPropertyPresence(
  mark: OoxmlElement,
  properties: 'pPr' | 'pPr rPr' | 'absent pPr' | 'trPr' | 'tcPr' | 'absent trPr' | 'absent tcPr'
): OoxmlElement {
  return {
    ...mark,
    namespaceBindings: [
      ...mark.namespaceBindings,
      { prefix: PREFIX, namespaceUri: INSERTED_PARAGRAPH_PROPERTY_NS },
    ],
    attributes: [
      ...mark.attributes,
      {
        kind: 'genericExtension',
        namespaceUri: INSERTED_PARAGRAPH_PROPERTY_NS,
        prefix: PREFIX,
        localName: 'properties',
        value: properties,
      },
    ],
  } as OoxmlElement;
}

/** A copied source container survives the inserted mark's acceptance after save/reopen. */
export function preservesInsertedParagraphProperty(node: OoxmlNode, kind: 'pPr' | 'rPr'): boolean {
  return preservesInsertedPropertyPresence(node, kind);
}

export function preservesInsertedPropertyPresence(
  node: OoxmlNode,
  kind: 'pPr' | 'rPr' | 'trPr' | 'tcPr'
): boolean {
  const value = propertyPresence(node);
  return value !== null && !value.startsWith('absent ') && value.split(' ').includes(kind);
}

export function withAbsentTablePropertyPresence(
  mark: OoxmlElement,
  kind: 'trPr' | 'tcPr'
): OoxmlElement {
  return withPropertyPresence(mark, `absent ${kind}`);
}

export function omitsInsertedTableProperty(node: OoxmlNode, kind: 'trPr' | 'tcPr'): boolean {
  return propertyPresence(node) === `absent ${kind}`;
}

export function hasInsertedPropertyPresence(node: OoxmlNode): boolean {
  return propertyPresence(node) !== null;
}

/** Complete paragraph creation owns an empty paragraph; a split owns only its new mark. */
export function ownsInsertedParagraph(node: OoxmlNode): boolean {
  const value = propertyPresence(node);
  return value === 'absent pPr' || value === 'pPr' || value === 'pPr rPr';
}

function propertyPresence(node: OoxmlNode): string | null {
  if (node.kind === 'textValue') return null;
  const fields = node.attributes.filter(
    (attr) => attr.namespaceUri === INSERTED_PARAGRAPH_PROPERTY_NS
  );
  return fields.length === 1 &&
    fields[0]!.localName === 'properties' &&
    ['pPr', 'pPr rPr', 'absent pPr', 'trPr', 'tcPr', 'absent trPr', 'absent tcPr'].includes(
      fields[0]!.value
    )
    ? fields[0]!.value
    : null;
}
