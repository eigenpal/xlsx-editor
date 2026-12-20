/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Existing x:c positions (CT_Cell, ECMA-376 Part 1, 18.3.1.4, @r ST_CellRef,
// 18.18.7). A row-major cell key needs 34 bits (18.17.5.1). Never narrow it
// to a 32-bit integer or allocate the empty positions between two keys.
const CAPACITY = 64;
type Step = () => void;
type Page = Float64Array | Branch;

interface Branch {
  readonly left: Page;
  readonly right: Page;
  readonly length: number;
  readonly last: number;
  readonly height: number;
}

const height = (page: Page) => ('left' in page ? page.height : 0);
const last = (page: Page) => ('left' in page ? page.last : page[page.length - 1]!);

function branch(left: Page, right: Page, step?: Step): Branch {
  step?.();
  return {
    left,
    right,
    length: left.length + right.length,
    last: last(right),
    height: 1 + Math.max(height(left), height(right)),
  };
}

function position(page: Float64Array, key: number, step?: Step): number {
  let lo = 0;
  let hi = page.length;
  while (lo < hi) {
    step?.();
    const mid = (lo + hi) >>> 1;
    if (page[mid]! < key) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

// A split or removal changes one child height by at most one. Rotate
// the two or three affected branches to restore the AVL height bound.
function balance(left: Page, right: Page, step: Step): Page {
  if ('left' in left && left.height > height(right) + 1) {
    const inner = left.right;
    if ('left' in inner && inner.height > height(left.left))
      return branch(branch(left.left, inner.left, step), branch(inner.right, right, step), step);
    return branch(left.left, branch(inner, right, step), step);
  }
  if ('left' in right && right.height > height(left) + 1) {
    const inner = right.left;
    if ('left' in inner && inner.height > height(right.right))
      return branch(branch(left, inner.left, step), branch(inner.right, right.right, step), step);
    return branch(branch(left, inner, step), right.right, step);
  }
  return branch(left, right, step);
}

function change(page: Page, key: number, present: boolean, step: Step): Page {
  step();
  if ('left' in page) {
    const low = key <= last(page.left);
    const child = low ? page.left : page.right;
    const next = change(child, key, present, step);
    if (child === next) return page;
    if (!next.length) return low ? page.right : page.left;
    const left = low ? next : page.left;
    const right = low ? page.right : next;
    // Merge only original leaf siblings. Merging again after a child
    // collapsed could lower this branch by two levels in one deletion.
    if (
      !present &&
      page.height === 1 &&
      !('left' in left) &&
      !('left' in right) &&
      left.length + right.length <= CAPACITY
    ) {
      step();
      const joined = new Float64Array(left.length + right.length);
      for (let i = 0; i < joined.length; i++) {
        step();
        joined[i] = i < left.length ? left[i]! : right[i - left.length]!;
      }
      return joined;
    }
    return balance(left, right, step);
  }

  const at = position(page, key, step);
  step();
  if ((page[at] === key) === present) return page;
  const length = page.length + (present ? 1 : -1);
  const split = length > CAPACITY ? length >>> 1 : length;
  step();
  const left = new Float64Array(split);
  if (length > split) step();
  const right = length > split ? new Float64Array(length - split) : undefined;
  let read = 0;
  for (let i = 0; i < length; i++) {
    step();
    if (!present && i === at) read++;
    const value = present && i === at ? key : page[read++]!;
    if (i < split) left[i] = value;
    else right![i - split] = value;
  }
  return right ? branch(left, right, step) : left;
}

/**
 * An immutable sequence of distinct cell keys. Only this module owns the
 * pages. No reader receives a writable view. A change shares all pages
 * outside one search path and its immediate neighbors.
 */
export class SheetKeys implements Iterable<number> {
  readonly #root: Page;

  private constructor(root: Page) {
    this.#root = root;
    Object.freeze(this);
  }

  static empty(): SheetKeys {
    return new SheetKeys(new Float64Array(0));
  }

  /**
   * The caller supplies existing keys in ascending order. An undefined
   * item reserves a step for row ordering. Build each page once. Leave
   * the partially built pages private if the caller stops reading.
   */
  static *build(sorted: Iterable<number | undefined>): Generator<undefined, SheetKeys> {
    const pages: Page[] = [];
    const chunk: number[] = [];
    for (const key of sorted) {
      yield undefined;
      if (key === undefined) continue;
      chunk.push(key);
      if (chunk.length === CAPACITY) {
        yield undefined;
        pages.push(new Float64Array(chunk));
        chunk.length = 0;
      }
    }
    if (chunk.length) {
      yield undefined;
      pages.push(new Float64Array(chunk));
    }
    if (!pages.length) return SheetKeys.empty();
    // Pair the tail first to reach a power of two. Pair every page
    // thereafter. Leaf depths differ by at most one.
    while (pages.length > 1) {
      const size = 2 ** Math.floor(Math.log2(pages.length - 1));
      const start = 2 * size - pages.length;
      let write = start;
      for (let i = start; i < pages.length; i += 2) {
        yield undefined;
        pages[write++] = branch(pages[i]!, pages[i + 1]!);
      }
      pages.length = size;
    }
    return new SheetKeys(pages[0]!);
  }

  get length(): number {
    return this.#root.length;
  }

  at(i: number): number | undefined {
    if (!Number.isInteger(i) || i < 0 || i >= this.length) return undefined;
    let page = this.#root;
    while ('left' in page) {
      if (i < page.left.length) page = page.left;
      else {
        i -= page.left.length;
        page = page.right;
      }
    }
    return page[i];
  }

  /** The first position whose key is at least the requested key. */
  lowerBound(key: number): number {
    let page = this.#root;
    let start = 0;
    while ('left' in page) {
      if (key <= last(page.left)) page = page.left;
      else {
        start += page.left.length;
        page = page.right;
      }
    }
    return start + position(page, key);
  }

  /** Charge each page visited or made, each key comparison and each key written. */
  with(key: number, present: boolean, step: Step): SheetKeys {
    const next = change(this.#root, key, present, step);
    return next === this.#root ? this : new SheetKeys(next);
  }

  *[Symbol.iterator](): Generator<number> {
    const stack = [this.#root];
    while (stack.length) {
      const page = stack.pop()!;
      if ('left' in page) stack.push(page.right, page.left);
      else yield* page;
    }
  }
}
