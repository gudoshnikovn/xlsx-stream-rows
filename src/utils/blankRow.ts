import type { Row } from '../types.js';

/**
 * Apply the `keepBlankRows` option to one row. A row is blank when it has no
 * cells or every value is `null` or `""`. Returns `undefined` to skip it, `[]`
 * for a kept blank row, and the row itself otherwise.
 */
export function applyKeepBlankRows(row: Row, keep: boolean): Row | undefined {
  for (const v of row) if (v !== null && v !== '') return row;
  return keep ? [] : undefined;
}
