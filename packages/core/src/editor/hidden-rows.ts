// The search of the row tree of a sheet index (`store/workbook/row-trie.ts`) for the next row that
// its own record does not hide (`x:row/@hidden` or a height of 0, `CT_Row`, ECMA-376 Part 1,
// 18.3.1.73), DOM-free. The file sets the number of hidden rows, so the search keeps, for each
// subtree, whether it hides every row. A node never changes, and an edit shares each node that it
// did not change with the revision before it (`withRecord`). So the first search past a hidden run
// reads its stored rows once, and a search after an edit reads at most the 4 changed nodes again.

import { MAX_ROWS } from '../store/index.ts';
import type { Element } from '../store/package/tree.ts';
import type { RowNode } from '../store/workbook/row-trie.ts';

/** The rule of a sheet for its hidden rows. */
export interface RowRule {
  /** Whether a row with no `x:row`, and a record with no height, is hidden (`zeroRows`). */
  readonly byDefault: boolean;
  /** Whether the record `el` hides its row. The answer depends only on `el` and `byDefault`. */
  hides(el: Element): boolean;
}

const BITS = 5;
const SLOTS = 32;
/** The level of the root of the row tree: levels 3 to 0 hold bits 19 to 0 of the row. */
const TOP = 3;

/** Whether a subtree hides each of its rows, for the rules without and with `byDefault`. */
const hiddenNodes = [new WeakMap<RowNode, boolean>(), new WeakMap<RowNode, boolean>()] as const;

/** Whether each row of a subtree is hidden. `work`, for tests, counts the records that it reads. */
function hidesAll(n: RowNode, rule: RowRule, work?: { rows: number }): boolean {
  const known = hiddenNodes[rule.byDefault ? 1 : 0];
  let all = known.get(n);
  if (all !== undefined) return all;
  all = rule.byDefault || n.kids.length === SLOTS;
  for (let i = 0; all && i < n.kids.length; i += 1) {
    const k = n.kids[i];
    if (work && k?.leaf) work.rows += 1;
    all = !k ? rule.byDefault : k.leaf ? rule.hides(k.el) : hidesAll(k, rule, work);
  }
  known.set(n, all);
  return all;
}

/**
 * The first row from `from` on (0-based, inside the grid) in the direction `dir` that `rule` does
 * not hide: `from` itself when it shows. Undefined when none shows to the edge of the grid. The
 * cost is the slots of the nodes on two paths of the tree, and the rows of each subtree that no
 * search read.
 */
export function nextShownRow(
  tree: RowNode | undefined,
  rule: RowRule,
  from: number,
  dir: 1 | -1,
  work?: { rows: number }
): number | undefined {
  const walk = (n: RowNode | undefined, level: number, base: number): number | undefined => {
    const span = 1 << (level * BITS);
    const at = Math.floor((from - base) / span);
    // The subtree that holds `from` starts at its slot, and a later one at its first slot.
    for (let i = Math.min(SLOTS - 1, Math.max(0, at)); i >= 0 && i < SLOTS; i += dir) {
      const k = n?.kids[i];
      const first = base + i * span;
      if (!k) {
        // No row of this slot has a record, so they are alike.
        if (!rule.byDefault)
          return dir > 0 ? Math.max(first, from) : Math.min(first + span - 1, from);
      } else if (k.leaf) {
        if (work) work.rows += 1;
        if (!rule.hides(k.el)) return first;
      } else if (!hidesAll(k, rule, work)) {
        const found = walk(k, level - 1, first);
        if (found !== undefined) return found;
      }
    }
    return undefined;
  };
  return from >= 0 && from < MAX_ROWS ? walk(tree, TOP, 0) : undefined;
}
