// The hidden lines of a test, from its two predicates.

import type { HiddenLines } from '../sheet-facts.ts';
import { MAX_COLS, MAX_ROWS } from '../../store/index.ts';

/** The lines that `row` and `col` hide, with a search that reads one line at a time. */
export function linesOf(
  hides: Partial<Pick<HiddenLines, 'row' | 'col'>> = {},
  first: Pick<HiddenLines, 'firstRow' | 'firstCol'> = {}
): HiddenLines {
  const { row = () => false, col = () => false } = hides;
  return {
    row,
    col,
    next(axis, i, dir) {
      const [hidden, count] = axis === 'row' ? [row, MAX_ROWS] : [col, MAX_COLS];
      for (let at = i; at >= 0 && at < count; at += dir) if (!hidden(at)) return at;
      return undefined;
    },
    ...first,
  };
}
