import { spyOn } from 'bun:test';
import { TableRowBoxes } from '../table-row-boxes.ts';

/** Watches which whole rows are laid out, until `mockRestore`. */
export const watchedRows = () =>
  spyOn(TableRowBoxes.prototype as unknown as { layOut(): unknown }, 'layOut');
