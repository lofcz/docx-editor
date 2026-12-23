// Whether the fields of a paragraph say anything about other paragraphs.
//
// A complex field (w:fldChar, CT_FldChar, ECMA-376 Part 1, 17.16.18) can begin in one paragraph and
// end in a later one. Then an edit of either decides what the paragraphs between them show. A field
// that begins and ends inside one paragraph, as a page reference or a caption number does, reaches
// no other. A table of contents (17.16.5.68) is a story matter also when it is that short.

import { fldCharType, fldSimpleInstr, instrTextValue, isInstrTextNode } from './field-nodes.ts';
import type { OoxmlElement, OoxmlNode } from './ooxml-tree.ts';

const TOC_START = /^\s*TOC\b/i;

const answers = new WeakMap<OoxmlElement, boolean>();

/** Every field of the paragraph begins and ends in it, and none is a table of contents. */
export function fieldsStayInside(paragraph: OoxmlElement): boolean {
  let stay = answers.get(paragraph);
  if (stay === undefined) answers.set(paragraph, (stay = readFields(paragraph)));
  return stay;
}

function readFields(paragraph: OoxmlElement): boolean {
  /** The instruction of each open field, null after its separator. */
  const open: (string | null)[] = [];
  const visit = (node: OoxmlNode): boolean => {
    if (node.kind === 'textValue') return true;
    const type = fldCharType(node);
    if (type === 'begin') {
      open.push('');
      return true;
    }
    if (type !== null) {
      const instruction = open.pop();
      if (instruction === undefined || (instruction !== null && TOC_START.test(instruction)))
        return false;
      if (type === 'separate') open.push(null);
      return true;
    }
    if (isInstrTextNode(node)) {
      if (open.length === 0) return false;
      const instruction = open[open.length - 1]!;
      if (instruction !== null) open[open.length - 1] = instruction + instrTextValue(node);
      return true;
    }
    if (TOC_START.test(fldSimpleInstr(node) ?? '')) return false;
    return node.children.every(visit);
  };
  return paragraph.children.every(visit) && open.length === 0;
}
