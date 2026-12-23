// Whether a range holds one of many single cells, for a caller that tests many ranges: the array
// formula ranges of a worksheet (`x:f/@ref`, `CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40) against
// the cells that a command changes. A file sets the number of both, so no test reads every cell.

/** `top, left, bottom, right`, 0-based and inclusive. */
type Box = readonly [top: number, left: number, bottom: number, right: number];

/** The first position of `list` in `[lo, hi)` whose value is at least `v`, else `hi`. */
function atLeast(list: Int32Array, v: number, lo = 0, hi = list.length): number {
  while (lo < hi) {
    const mid = (lo + hi) >> 1;
    if (list[mid]! < v) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * A test of a range against `cells`. The cells ascend by row, and level `k` keeps the columns of
 * each block of `2 ** k` cells in order. The rows of a range are a run of cells, which at most two
 * blocks of each level cover, so a test costs the square of the logarithm of the cells. `work`
 * counts the blocks that the tests read.
 */
export function cellsInBox(
  cells: readonly { readonly row: number; readonly col: number }[],
  work?: { blocksRead: number }
): (box: Box) => boolean {
  const sorted = [...cells].sort((a, b) => a.row - b.row || a.col - b.col);
  const rows = Int32Array.from(sorted, (c) => c.row);
  const levels = [Int32Array.from(sorted, (c) => c.col)];
  for (let size = 2; size <= rows.length; size *= 2) {
    const level = levels[levels.length - 1]!.slice();
    for (let i = 0; i + size <= level.length; i += size) level.subarray(i, i + size).sort();
    levels.push(level);
  }
  return ([top, left, bottom, right]) => {
    const end = atLeast(rows, bottom + 1);
    for (let i = atLeast(rows, top); i < end;) {
      let k = 0;
      while (i % (2 << k) === 0 && i + (2 << k) <= end) k += 1;
      if (work) work.blocksRead += 1;
      const next = i + (1 << k);
      const found = atLeast(levels[k]!, left, i, next);
      if (found < next && levels[k]![found]! <= right) return true;
      i = next;
    }
    return false;
  };
}
