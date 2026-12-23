// Adjacent floating tables that share one position stack into one table.
//
// Two `w:tbl` elements with no paragraph between them and identical `w:tblpPr` attributes form
// one floating table: the later one starts at the bottom of the earlier one, with no gap and
// without its own offset. Tables whose positions differ, or that have a paragraph between them,
// keep their own placement and may overlap.

import { WML_NAMESPACE_URI, type OoxmlElement } from '@docx-editor.dev/core/store';
import type { BlockFragmentRecord, TableFragmentRecord } from './semantic-records.ts';
import type { PositionedTableAnchor } from './table-float-position.ts';

function tblpPr(table: OoxmlElement): OoxmlElement | undefined {
  for (const child of table.children) {
    if (
      child.kind === 'textValue' ||
      child.namespaceUri !== WML_NAMESPACE_URI ||
      child.localName !== 'tblPr'
    )
      continue;
    for (const property of child.children)
      if (
        property.kind !== 'textValue' &&
        property.namespaceUri === WML_NAMESPACE_URI &&
        property.localName === 'tblpPr'
      )
        return property;
  }
  return undefined;
}

function sameAttributes(a: OoxmlElement, b: OoxmlElement): boolean {
  const attributesA = a.attributes.filter(
    (attribute) => attribute.namespaceUri === WML_NAMESPACE_URI
  );
  const attributesB = b.attributes.filter(
    (attribute) => attribute.namespaceUri === WML_NAMESPACE_URI
  );
  if (attributesA.length !== attributesB.length) return false;
  return attributesA.every((attribute) =>
    attributesB.some(
      (other) =>
        other.localName === attribute.localName &&
        other.namespaceUri === attribute.namespaceUri &&
        other.value === attribute.value
    )
  );
}

/** Whether two tables carry `w:tblpPr` elements with identical attributes. */
export function sameTablePosition(a: OoxmlElement, b: OoxmlElement): boolean {
  const own = tblpPr(a);
  const theirs = tblpPr(b);
  return own !== undefined && theirs !== undefined && sameAttributes(own, theirs);
}

/** The table `table` stacks below: the floating table right before it with the same position. */
export function stackPartner(
  positioned: readonly PositionedTableAnchor[],
  table: PositionedTableAnchor
): PositionedTableAnchor | undefined {
  const previous = positioned.find((candidate) => candidate.sourceIndex === table.sourceIndex - 1);
  if (!previous || previous.anchorId !== table.anchorId) return undefined;
  return sameTablePosition(table.table, previous.table) ? previous : undefined;
}

/** The last fragment of `tableId` among `fragments`, when that table is on the page. */
export function lastTableFragment(
  fragments: readonly BlockFragmentRecord[],
  tableId: string
): TableFragmentRecord | undefined {
  for (let index = fragments.length - 1; index >= 0; index--) {
    const fragment = fragments[index]!;
    if (fragment.kind === 'table' && fragment.tableId === tableId) return fragment;
  }
  return undefined;
}

/**
 * The top that puts `table` right below its stack partner's fragment on this page, whatever its
 * vertical anchor, or `undefined` when it does not stack or the partner is not on the page.
 */
export function stackedTop(
  positioned: readonly PositionedTableAnchor[],
  table: PositionedTableAnchor,
  fragments: readonly BlockFragmentRecord[]
): number | undefined {
  const partner = stackPartner(positioned, table);
  const below = partner && lastTableFragment(fragments, partner.table.id);
  return below ? below.box.y + below.box.height : undefined;
}
