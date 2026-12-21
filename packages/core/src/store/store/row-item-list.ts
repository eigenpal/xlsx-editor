// A list of items kept in the order of their cell keys, split into blocks (change
// `workbook-action-performance`, task 2.2). The derived facts of `row-facts.ts` keep the formula
// masters and the cells that refuse a clear in such a list. A cell belongs to exactly one row
// element (`CT_Row`, ECMA-376 Part 1, 18.3.1.73), so a row delta replaces the items of each
// changed row and keeps every other item.
//
// An edit of a row that holds an item copies only the blocks that hold or gain items of the
// changed rows, and the list of block references. Every other block is the same array as in the
// previous revision. A copied block holds no item of a changed row from before the edit, so no
// new list keeps an obsolete row element. A block holds at most `BLOCK_MAX` items: the bound is a
// constant, never a number from the file. The lists are immutable after they are built.

import { MAX_COLS } from '../cell-ref.ts';
import type { Element } from '../package/tree.ts';
import type { RowDelta } from '../workbook/row-delta.ts';
import { countWork } from '../work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** The items of a new block, and the most items that a patched block keeps before it splits. */
const BLOCK = 32;
const BLOCK_MAX = 2 * BLOCK;

/**
 * Counts what a patch copied (`work-probe.ts`): one new list of block references, the references
 * that it holds, and the items of the blocks that it rebuilt. The list of references is the one
 * copy that grows with the items of the list: one reference for each `BLOCK` items.
 */
function countCopies(references: number, items: number): void {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('rowItemListCopies');
    countWork('rowItemReferencesCopied', references);
    countWork('rowItemsCopied', items);
  }
}

// The accessor of `rowItemBlocksForTest`, set by the class below outside a shipped build.
let blocksOf: (<T>(list: RowItemList<T>) => readonly (readonly T[])[]) | undefined;

/**
 * An immutable list of items in ascending order of `keyOf` (a `cellKey`), in blocks. `weight`
 * is the sum of `weigh` over the items, kept for each block, so a count over the items costs the
 * changed blocks.
 */
export class RowItemList<T> implements Iterable<T> {
  readonly #blocks: readonly (readonly T[])[];
  readonly #weights: readonly number[];
  readonly length: number;
  readonly weight: number;

  private constructor(blocks: readonly (readonly T[])[], weights: readonly number[]) {
    this.#blocks = blocks;
    this.#weights = weights;
    let length = 0;
    let weight = 0;
    for (let i = 0; i < blocks.length; i += 1) {
      length += blocks[i]!.length;
      weight += weights[i]!;
    }
    this.length = length;
    this.weight = weight;
  }

  /** The list of `items`, which ascend by key. */
  static of<T>(items: readonly T[], weigh: (item: T) => number = () => 0): RowItemList<T> {
    const blocks: T[][] = [];
    const weights: number[] = [];
    for (let i = 0; i < items.length; i += BLOCK) {
      const block = items.slice(i, i + BLOCK);
      blocks.push(block);
      weights.push(weightOf(block, weigh));
    }
    return new RowItemList(blocks, weights);
  }

  *[Symbol.iterator](): Iterator<T> {
    for (const block of this.#blocks) yield* block;
  }

  /**
   * The list after a delta: the items of each changed row go, and `itemsOf` gives the items of
   * its new element, which ascend by key inside that row. The same list when no changed row held
   * or gains an item. Undefined when `itemsOf` refuses a row. The changes of the delta ascend by
   * row (`wellFormedChanges`). The work probe counts what the patch copied.
   */
  patch(
    keyOf: (item: T) => number,
    delta: RowDelta,
    itemsOf: (row: number, after: Element) => readonly T[] | undefined,
    weigh: (item: T) => number = () => 0
  ): RowItemList<T> | undefined {
    // Each changed row with its key range and its new items.
    const rows: { lo: number; hi: number; added: readonly T[] }[] = [];
    for (const c of delta.changes) {
      const row = c.row - 1;
      const added = c.after ? itemsOf(row, c.after) : [];
      if (!added) return undefined;
      rows.push({ lo: row * MAX_COLS, hi: (row + 1) * MAX_COLS, added });
    }
    const blocks = this.#blocks;
    if (blocks.length === 0) {
      const added = rows.flatMap((r) => r.added);
      if (added.length === 0) return this;
      const out = RowItemList.of(added, weigh);
      countCopies(out.#blocks.length, added.length);
      return out;
    }
    // The first block whose last key is at or past `key`, else `blocks.length`. A binary
    // search: a row that no block holds costs the log of the blocks, never a scan of them.
    const blockAt = (key: number): number => {
      let lo = 0;
      let hi = blocks.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        const block = blocks[mid]!;
        if (keyOf(block[block.length - 1]!) < key) lo = mid + 1;
        else hi = mid;
      }
      return lo;
    };
    // The first item of `block` with a key at or past `key`.
    const itemAt = (block: readonly T[], key: number): number => {
      let lo = 0;
      let hi = block.length;
      while (lo < hi) {
        const mid = (lo + hi) >>> 1;
        if (keyOf(block[mid]!) < key) lo = mid + 1;
        else hi = mid;
      }
      return lo;
    };
    // The block that gets the new items of each row (the first block whose last key is at or
    // past the row, else the last block), and the blocks that hold an item of a changed row or
    // get new items. Only these are rebuilt.
    const home: number[] = [];
    const touched = new Set<number>();
    for (const r of rows) {
      const first = blockAt(r.lo);
      const at = Math.min(first, blocks.length - 1);
      home.push(at);
      if (r.added.length > 0) touched.add(at);
      for (let i = first; i < blocks.length; i += 1) {
        const block = blocks[i]!;
        if (keyOf(block[i === first ? itemAt(block, r.lo) : 0]!) >= r.hi) break;
        touched.add(i);
      }
    }
    // No changed row held an item or gains one: the same list, with nothing allocated.
    if (touched.size === 0) return this;
    const outBlocks: (readonly T[])[] = [];
    const outWeights: number[] = [];
    let written = 0;
    let r0 = 0;
    for (let i = 0; i < blocks.length; i += 1) {
      if (!touched.has(i)) {
        outBlocks.push(blocks[i]!);
        outWeights.push(this.#weights[i]!);
        continue;
      }
      // The homes ascend with the rows, so the rows at home in this block follow `r0`, and the
      // first row at home in a later block ends them: each row is passed once in all.
      while (r0 < rows.length && home[r0]! < i) r0 += 1;
      // Merge the kept items of the block with the new items of the rows at home in it.
      const merged: T[] = [];
      let k = r0;
      const flush = (key: number) => {
        for (; k < rows.length && home[k] === i && rows[k]!.lo <= key; k += 1)
          for (const item of rows[k]!.added) merged.push(item);
      };
      for (const item of blocks[i]!) {
        const key = keyOf(item);
        flush(key);
        if (!inChangedRow(rows, key)) merged.push(item);
      }
      flush(Number.POSITIVE_INFINITY);
      if (typeof __XLSX_SHIPPING__ === 'undefined') written += merged.length;
      // An empty block goes; a block past `BLOCK_MAX` splits into blocks of `BLOCK`.
      const parts =
        merged.length <= BLOCK_MAX
          ? [merged]
          : Array.from({ length: Math.ceil(merged.length / BLOCK) }, (_, n) =>
              merged.slice(n * BLOCK, (n + 1) * BLOCK)
            );
      for (const block of parts) {
        if (block.length === 0) continue;
        outBlocks.push(block);
        outWeights.push(weightOf(block, weigh));
      }
    }
    countCopies(outBlocks.length, written);
    return new RowItemList(outBlocks, outWeights);
  }

  static {
    // The accessor of `rowItemBlocksForTest`. A shipped build removes it.
    if (typeof __XLSX_SHIPPING__ === 'undefined') blocksOf = (list) => list.#blocks;
  }
}

/**
 * @internal The blocks of `list`, for the tests of block reuse. Not on any entry, and absent from
 * a shipped build.
 */
export function rowItemBlocksForTest<T>(list: RowItemList<T>): readonly (readonly T[])[] {
  if (!blocksOf) throw new Error('the blocks are not readable in a shipped build');
  return blocksOf(list);
}

/** Whether `key` is in a changed row. The rows ascend, and are few: a delta lists them. */
function inChangedRow(rows: readonly { lo: number; hi: number }[], key: number): boolean {
  let lo = 0;
  let hi = rows.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (rows[mid]!.hi <= key) lo = mid + 1;
    else hi = mid;
  }
  return lo < rows.length && rows[lo]!.lo <= key;
}

function weightOf<T>(block: readonly T[], weigh: (item: T) => number): number {
  let w = 0;
  for (const item of block) w += weigh(item);
  return w;
}
