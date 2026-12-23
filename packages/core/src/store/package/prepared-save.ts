// A save in two halves. The editor prepares it, which needs the document and its layout; the
// file can then be written anywhere from the package alone, for example in a worker.

import { writeOoxmlPackage, type OoxmlPackage } from './ooxml-package.ts';
import {
  withFittedVmlTextboxHeights,
  type LaidOutVmlTextboxHeight,
} from './vml-fit-height-export.ts';

/**
 * What a save takes from the pages, as plain data. The document already holds the rest: the
 * editor writes pending input and field results into it when it prepares the save.
 * @public
 */
export interface PreparedSave {
  /** Text boxes that fit their text, with the height the pages show. Empty for most documents. */
  readonly textboxHeights: readonly LaidOutVmlTextboxHeight[];
}

/** The package that the file holds. The same package when the pages add nothing. @internal */
export function preparedPackage(pkg: OoxmlPackage, prepared: PreparedSave | null): OoxmlPackage {
  return prepared && prepared.textboxHeights.length > 0
    ? withFittedVmlTextboxHeights(pkg, prepared.textboxHeights)
    : pkg;
}

/**
 * Write the file of a save that the editor prepared (`PaginatedSurface.prepareSave`). The bytes
 * are those of the editor's own save, when `pkg` holds the same nodes under the same ids and
 * `options` name the same export of review references.
 * @public
 */
export function writePreparedPackage(
  pkg: OoxmlPackage,
  prepared: PreparedSave | null,
  options?: Parameters<typeof writeOoxmlPackage>[1]
): Uint8Array {
  return writeOoxmlPackage(preparedPackage(pkg, prepared), options);
}
