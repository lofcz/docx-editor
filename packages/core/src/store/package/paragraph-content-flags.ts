import type { OoxmlElement, OoxmlNode } from './ooxml-tree.ts';
import { MAX_XML_DEPTH } from './xml-reader.ts';

export const FIELD = 1;
export const BOOKMARK = 2;
export const NESTED_PARAGRAPH = 4;
export const LINK = 8;
export const DRAWING = 16;
export const DESCENDANT_ID = 32;
export const MOVE_START = 64;
export const MOVE_NODE = 128;
export const CONTROL = 256;
export const BREAK = 512;
export const SYMBOL = 1024;
/** A reference to a footnote or an endnote. */
export const NOTE = 2048;
/** A recorded change of formatting: `w:rPrChange` or `w:pPrChange` (17.13.5.31, 17.13.5.29). */
export const FORMAT_CHANGE = 4096;
/** A comment's range or reference: `w:commentRangeStart`, `w:commentRangeEnd`, `w:commentReference`. */
export const COMMENT = 8192;
/** Any element that can record a tracked change, of text, a mark, a property or a table cell. */
export const REVISION = 16384;
/** An element below the paragraph that binds a namespace prefix. */
export const NAMESPACE = 32768;
/** The marker of a paragraph that a review decision removed (`retired-paragraph.ts`). */
export const RETIRED = 65536;
/** Text with a phonetic guide: `w:ruby` (CT_Ruby, 17.3.3.25). */
export const RUBY = 131072;
/** Every flag: the answer for a node that is not a paragraph, or a scan that gave up. */
const ALL =
  FIELD |
  BOOKMARK |
  NESTED_PARAGRAPH |
  LINK |
  DRAWING |
  DESCENDANT_ID |
  MOVE_START |
  MOVE_NODE |
  CONTROL |
  BREAK |
  SYMBOL |
  NOTE |
  FORMAT_CHANGE |
  COMMENT |
  REVISION |
  NAMESPACE |
  RETIRED |
  RUBY;

/**
 * What an element's name says, in any namespace. One lookup per element: a whole document is
 * read once for all flags when it opens, and every later reader stops at a paragraph without
 * its flag.
 */
const FLAGS_BY_NAME: ReadonlyMap<string, number> = new Map([
  // w:fldChar (CT_FldChar, §17.16.18), w:fldSimple (CT_SimpleField, §17.16.19), and an
  // instruction (CT_Text, §17.16.23), which stands alone in a damaged field.
  ['fldChar', FIELD],
  ['fldSimple', FIELD],
  ['instrText', FIELD],
  ['delInstrText', FIELD],
  // A w:br (CT_Br, §17.3.3.1) can move the text after a bookmark.
  // Include breaks inside saved field results, even in an atomic field.
  ['br', BREAK],
  ['bookmarkStart', BOOKMARK], // CT_Bookmark, §17.13.6.2
  // w:drawing (CT_Drawing, §17.3.3.9), w:object (CT_Object, §17.3.3.19),
  // and legacy or alternate representations all require the drawing walk.
  ['drawing', DRAWING],
  ['AlternateContent', DRAWING],
  ['pict', DRAWING],
  ['object', DRAWING],
  ['hyperlink', LINK], // w:hyperlink, CT_Hyperlink, §17.16.22
  ['p', NESTED_PARAGRAPH],
  // A w:txbxContent (CT_TxbxContent, §20.4.2.38) is a nested story even with no
  // w:p yet, so the text box scan can trust a negative answer.
  ['txbxContent', NESTED_PARAGRAPH],
  // w:footnoteReference and w:endnoteReference (CT_FtnEdnRef, §17.11.14 and §17.11.7).
  ['footnoteReference', NOTE],
  ['endnoteReference', NOTE],
  ['sym', SYMBOL], // A w:sym (CT_Sym, §17.3.3.30) names a face apart from w:rFonts.
  // Include generic w:sdt wrappers (CT_SdtRun, §17.5.2.31 and
  // CT_SdtBlock, §17.5.2.29) in the negative test for controls.
  ['sdt', CONTROL],
  // w:commentRangeStart, w:commentRangeEnd (CT_MarkupRange, §17.13.4.4 and §17.13.4.3) and
  // w:commentReference (CT_Markup, §17.13.4.5).
  ['commentRangeStart', COMMENT],
  ['commentRangeEnd', COMMENT],
  ['commentReference', COMMENT],
  // The tracked changes of §17.13.5. `revision-site-candidates.ts` classifies them.
  ['ins', REVISION],
  ['del', REVISION],
  ['moveFrom', REVISION],
  ['moveTo', REVISION],
  ['moveFromRangeStart', REVISION],
  ['moveToRangeStart', REVISION],
  ['cellIns', REVISION],
  ['cellDel', REVISION],
  ['cellMerge', REVISION],
  ['numberingChange', REVISION],
  ['rPrChange', REVISION | FORMAT_CHANGE],
  ['pPrChange', REVISION | FORMAT_CHANGE],
  ['trPrChange', REVISION],
  ['tcPrChange', REVISION],
  ['tblPrChange', REVISION],
  ['tblPrExChange', REVISION],
  ['tblGridChange', REVISION],
  ['sectPrChange', REVISION],
  ['ruby', RUBY],
  ['retired', RETIRED],
  ['joined', RETIRED],
]);
export const PARAGRAPH_FLAG_NODE_LIMIT = 4096;

// w:moveFrom, w:moveTo (CT_RunTrackChange, §§17.13.5.22, 17.13.5.25),
// w:moveFromRangeEnd, w:moveToRangeEnd (CT_MarkupRange, §§17.13.5.23,
// 17.13.5.27) and their starts (CT_MoveBookmark, §§17.13.5.24, 17.13.5.28).
export function isMoveKind(kind: OoxmlNode['kind']): boolean {
  return (
    kind === 'moveFromRangeStart' ||
    kind === 'moveToRangeStart' ||
    kind === 'moveFromRangeEnd' ||
    kind === 'moveToRangeEnd' ||
    kind === 'revisionMoveFrom' ||
    kind === 'revisionMoveTo'
  );
}
const flags = new WeakMap<OoxmlNode, number>();

/**
 * The field, reference, review and font scans share this negative test on immutable
 * w:p (CT_P, ECMA-376 Part 1, 17.3.1.22). Include generic and foreign names:
 * a positive answer always leaves interpretation to the original reader.
 * On a large or deep subtree give up the shortcut, never truncate a scan.
 */
export function paragraphContentFlags(paragraph: OoxmlNode): number {
  if (paragraph.kind !== 'paragraph') return ALL;
  const known = flags.get(paragraph);
  if (known !== undefined) return known;
  let found = 0;
  let left = PARAGRAPH_FLAG_NODE_LIMIT;
  let hasProperties = false;
  function visit(node: OoxmlNode, depth: number): void {
    if (--left < 0 || depth > MAX_XML_DEPTH) {
      found = ALL;
      return;
    }
    if (node.kind === 'textValue') return;
    found |= FLAGS_BY_NAME.get(node.localName) ?? 0;
    if (node.kind === 'table') found |= NESTED_PARAGRAPH;
    else if (node.kind === 'contentControl') found |= CONTROL;
    if (node.namespaceBindings.length > 0) found |= NAMESPACE;
    // A story revision site needs w:id, for example w:ins and w:del
    // (CT_RunTrackChange, ECMA-376 Part 1, 17.13.5.18 and 17.13.5.14).
    // Include all namespaces and names. A false positive only costs a full scan.
    if (!(found & DESCENDANT_ID)) {
      for (const attr of node.attributes) {
        if (attr.localName === 'id') {
          found |= DESCENDANT_ID;
          break;
        }
      }
    }
    // The move scan also handles markers without an id. w:moveFromRangeStart
    // and w:moveToRangeStart use CT_MoveBookmark (Part 1, 17.13.5.24 and 17.13.5.28).
    if (node.kind === 'moveFromRangeStart' || node.kind === 'moveToRangeStart') found |= MOVE_START;
    if (isMoveKind(node.kind)) found |= MOVE_NODE;
    // The numbering scan needs every w:pPr (CT_PPr, §17.3.1.26).
    if (node.kind === 'paragraphProperties') {
      if (depth !== 1 || hasProperties) found |= NESTED_PARAGRAPH;
      hasProperties = true;
    }
    for (const child of node.children) {
      if (found === ALL) break;
      visit(child, depth + 1);
    }
  }
  for (const child of paragraph.children) {
    if (found === ALL) break;
    visit(child, 1);
  }
  flags.set(paragraph, found);
  return found;
}

const rowFlags = new WeakMap<OoxmlNode, number>();

/** What a w:tr (CT_Row, §17.4.78) holds: its cells, their properties and every paragraph below. */
function tableRowFlags(row: OoxmlElement): number {
  const known = rowFlags.get(row);
  if (known !== undefined) return known;
  let found = 0;
  const visit = (node: OoxmlNode, depth: number): void => {
    if (node.kind === 'textValue') return;
    if (node.kind === 'paragraph') found |= paragraphContentFlags(node);
    else if (node.kind === 'tableRow') found |= tableRowFlags(node);
    else if (depth > MAX_XML_DEPTH) found = ALL;
    else {
      found |= FLAGS_BY_NAME.get(node.localName) ?? 0;
      if (node.kind === 'contentControl') found |= CONTROL;
      for (const child of node.children) visit(child, depth + 1);
    }
  };
  for (const child of row.children) visit(child, 1);
  rowFlags.set(row, found);
  return found;
}

/**
 * Whether `node` is a paragraph or a table row that holds nothing with `flag`, at any depth, so a
 * walk that looks for it can pass over the node. The flag is one that {@link FLAGS_BY_NAME} gives.
 * An edit makes new nodes only on its path: every other row and paragraph answers from memory.
 */
export function holdsNone(node: OoxmlNode, flag: number): boolean {
  if (node.kind === 'paragraph') return !(paragraphContentFlags(node) & flag);
  return node.kind === 'tableRow' && !(tableRowFlags(node) & flag);
}

/** Give `next`, a copy of `paragraph` with the same children, the flags already read. */
export function carryParagraphFlags(paragraph: OoxmlNode, next: OoxmlNode): void {
  const known = flags.get(paragraph);
  if (known !== undefined && 'children' in paragraph && 'children' in next)
    if (paragraph.children === next.children) flags.set(next, known);
}
