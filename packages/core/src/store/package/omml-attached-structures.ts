// Accents, group characters, limits, function names, and phantoms (ECMA-376 Part 1, 22.1.2):
// OMML to expression, and expression to OMML properties.

import type { EquationControlSource, EquationExpression } from './omml-equation-expression.ts';
import {
  DEFAULT_ACCENT_CHARACTER,
  DEFAULT_GROUP_CHARACTER,
  attachedCharacter,
  mathOnOff,
  mathVal,
} from './omml-structure-support.ts';
import { equationMathChild as namedChild } from './omml-run-format.ts';
import type { OoxmlGenericElementNode, OoxmlNode } from './ooxml-tree.ts';

/** The expressions of this module. */
type AttachedExpression = Extract<
  EquationExpression,
  { readonly kind: 'accent' | 'groupCharacter' | 'limit' | 'function' | 'phantom' }
>;

/** What reading one structure needs from the projection. */
interface AttachedReader {
  readonly container: (node: OoxmlGenericElementNode) => EquationExpression;
  /** Add a drawn character that is a property, not text, to the projected text. */
  readonly drawn: (character: string) => void;
  readonly control: (propertyName: string) => EquationControlSource;
}

/** The drawn character that follows the text of `node`: a property, not text. Often empty. */
export function trailingCharacter(node: OoxmlGenericElementNode): string {
  return node.localName === 'acc' || node.localName === 'groupChr' ? attachedCharacter(node) : '';
}

/**
 * Read a supported `m:acc` (22.1.2.1), `m:groupChr` (22.1.2.41), `m:limLow` (22.1.2.54),
 * `m:limUpp` (22.1.2.56), `m:func` (22.1.2.39), or `m:phant` (22.1.2.81). Null for others.
 */
export function readAttachedStructure(
  node: OoxmlGenericElementNode,
  reader: AttachedReader
): AttachedExpression | null {
  const part = (name: string) => reader.container(namedChild(node, name)!);
  switch (node.localName) {
    case 'acc': {
      const body = part('e');
      const character = attachedCharacter(node);
      reader.drawn(character);
      return Object.freeze({ kind: 'accent', body, character, ...reader.control('accPr') });
    }
    case 'groupChr': {
      const body = part('e');
      const character = attachedCharacter(node);
      reader.drawn(character);
      const property = namedChild(node, 'groupChrPr');
      const position = property && namedChild(property, 'pos');
      const justification = property && namedChild(property, 'vertJc');
      return Object.freeze({
        kind: 'groupCharacter',
        body,
        character,
        position: position && mathVal(position) === 'top' ? 'top' : 'bottom',
        // An omitted `m:vertJc` is `top`.
        verticalJustification: justification && mathVal(justification) === 'bot' ? 'bottom' : 'top',
        ...reader.control('groupChrPr'),
      });
    }
    case 'limLow':
    case 'limUpp':
      return Object.freeze({
        kind: 'limit',
        base: part('e'),
        limit: part('lim'),
        position: node.localName === 'limUpp' ? 'above' : 'below',
        ...reader.control(`${node.localName}Pr`),
      });
    case 'func':
      return Object.freeze({
        kind: 'function',
        name: part('fName'),
        body: part('e'),
        ...reader.control('funcPr'),
      });
    case 'phant': {
      const property = namedChild(node, 'phantPr');
      const flag = (name: string) => mathOnOff(property && namedChild(property, name));
      return Object.freeze({
        kind: 'phantom',
        body: part('e'),
        // An omitted `m:show` shows the body.
        show: !property || !namedChild(property, 'show') || flag('show'),
        zeroWidth: flag('zeroWid'),
        zeroAscent: flag('zeroAsc'),
        zeroDescent: flag('zeroDesc'),
        transparent: flag('transp'),
        ...reader.control('phantPr'),
      });
    }
    default:
      return null;
  }
}

/** The OMML spelling of one structure: names, properties in schema order, and arguments. */
export interface AttachedMarkup {
  readonly name: string;
  readonly properties: readonly OoxmlNode[];
  readonly parts: readonly (readonly [name: string, value: EquationExpression])[];
}

/** Spell `expression`, with `value` writing one property with its `m:val`. */
export function attachedMarkup(
  expression: AttachedExpression,
  value: (localName: string, val: string) => OoxmlNode
): AttachedMarkup {
  const side = (name: string, position: 'top' | 'bottom') =>
    value(name, position === 'top' ? 'top' : 'bot');
  switch (expression.kind) {
    case 'accent':
      return {
        name: 'acc',
        properties:
          expression.character === DEFAULT_ACCENT_CHARACTER
            ? []
            : [value('chr', expression.character)],
        parts: [['e', expression.body]],
      };
    case 'groupCharacter':
      return {
        name: 'groupChr',
        properties: [
          ...(expression.character === DEFAULT_GROUP_CHARACTER
            ? []
            : [value('chr', expression.character)]),
          ...(expression.position === 'top' ? [side('pos', 'top')] : []),
          ...(expression.verticalJustification === 'bottom' ? [side('vertJc', 'bottom')] : []),
        ],
        parts: [['e', expression.body]],
      };
    case 'limit':
      return {
        name: expression.position === 'above' ? 'limUpp' : 'limLow',
        properties: [],
        parts: [
          ['e', expression.base],
          ['lim', expression.limit],
        ],
      };
    case 'function':
      return {
        name: 'func',
        properties: [],
        parts: [
          ['fName', expression.name],
          ['e', expression.body],
        ],
      };
    case 'phantom':
      return {
        name: 'phant',
        properties: [
          ...(expression.show ? [] : [value('show', '0')]),
          ...(expression.zeroWidth ? [value('zeroWid', '1')] : []),
          ...(expression.zeroAscent ? [value('zeroAsc', '1')] : []),
          ...(expression.zeroDescent ? [value('zeroDesc', '1')] : []),
          ...(expression.transparent ? [value('transp', '1')] : []),
        ],
        parts: [['e', expression.body]],
      };
  }
}
