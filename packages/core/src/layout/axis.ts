// The offset index of one grid axis (design D6): the size of every row or column, and the
// offset of any of them, without a walk over the axis.
//
// The axis is a default size plus sorted segments of indexes with their own size (an `x:col`
// range from `@min` to `@max`, `CT_Col`; a row with `x:row/@ht`, `CT_Row`; a hidden row). Lookups are binary searches over the segments, so the
// cost depends on the number of segments, which is in proportion to the content of the file,
// never on the sheet size: the offset of row 1048576 is one search.
//
// The segments are kept in blocks (change `workbook-action-performance`, task 2.3). Each block
// holds the offsets of its segments from its own base index, so `axisWithSizes` can change the
// size of a few indexes by rebuilding the blocks that hold them, and share every other block
// with the previous axis. The new axis copies one list of block references and one offset for
// each block: one entry for each `BLOCK` segments. An axis whose sizes and default size are all
// exact (`exactSize`: a multiple of 1/1024 point, at most 2^20 points) splits into blocks of
// `BLOCK`. Every sum and product of such sizes over at most 2^20 indexes is exact in a double, so
// the answers do not depend on where the blocks start. A whole number of pixels at 72, 96, 144 or
// 192 pixels per inch is exact. Any other axis is one block, and adds its offsets in the same
// order as a flat list. Each block keeps whether its own sizes are exact, so a changed axis
// reads the sizes of the blocks that it rebuilds and no other size.

import { countWork } from '../store/work-probe.ts';
// Defined as `true` in the package build, so each work probe below is dead code there
// (`work-probe.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** A run of indexes with one size. Indexes are 0-based and inclusive. */
export interface AxisSegment {
  readonly first: number;
  readonly last: number;
  /** Size in points. 0 for a hidden row or column. */
  readonly size: number;
}

/** The segments of a new block, and the most segments that a changed block keeps before it splits. */
const BLOCK = 32;
const BLOCK_MAX = 2 * BLOCK;

/** A run of segments, with their offsets from the start of index `base`. */
interface Block {
  /** Ascending, apart, and never empty. */
  readonly segs: readonly AxisSegment[];
  /** 0 for the first block of a new axis, else at most the first index of the first segment. */
  readonly base: number;
  /** The offset of the first index of each segment from the start of index `base`. */
  readonly local: readonly number[];
  /** The offset of the end of the last segment from the start of index `base`. */
  readonly extent: number;
  /** Whether every size of `segs` is exact (`exactSize`). */
  readonly exact: boolean;
}

/** The block of `segs` from `base`: the offsets add in the order of a flat list from `base`. */
function blockOf(segs: readonly AxisSegment[], base: number, defaultSize: number): Block {
  const local: number[] = [];
  let offset = 0;
  let next = base;
  let exact = true;
  for (const s of segs) {
    offset += (s.first - next) * defaultSize;
    local.push(offset);
    offset += (s.last - s.first + 1) * s.size;
    next = s.last + 1;
    if (exact && !exactSize(s.size)) exact = false;
  }
  return { segs, base, local, extent: offset, exact };
}

/**
 * Whether `size` is exact on an axis: a multiple of 1/1024 point, from 0 to 2^20 points. The
 * offsets of such sizes over at most 2^20 indexes stay below 2^50 units of 1/1024 point, so a
 * double holds every sum and product of them exactly, in any order.
 */
export function exactSize(size: number): boolean {
  return size >= 0 && size <= 2 ** 20 && Number.isInteger(size * 1024);
}

/** Whether every size of `segs` and the default size are exact (`exactSize`). */
function exact(segs: readonly AxisSegment[], defaultSize: number): boolean {
  if (!exactSize(defaultSize)) return false;
  for (const s of segs) if (!exactSize(s.size)) return false;
  return true;
}

/** One change of `axisWithSizes`: the size of index `index`, or undefined for the default. */
export interface AxisChange {
  readonly index: number;
  readonly size: number | undefined;
}

// The factory and the reader of `axisWithSizes`, set by the class below.
let axisOf: (
  count: number,
  defaultSize: number,
  blocks: readonly Block[],
  exact: boolean
) => AxisIndex;
let blocksOf: (axis: AxisIndex) => readonly Block[];
let exactOf: (axis: AxisIndex) => boolean;
let segmentSizeOf: (axis: AxisIndex, i: number) => number | undefined;
let nextVisibleOf: (axis: AxisIndex, i: number) => number | undefined;

export class AxisIndex {
  /** The number of indexes on the axis: 1048576 rows or 16384 columns. */
  readonly count: number;
  readonly defaultSize: number;
  #blocks: readonly Block[] = [];
  /** The first index of the first segment of each block. */
  #firsts: readonly number[] = [];
  /** The offset of the start of the base index of each block. */
  #starts: readonly number[] = [];
  /** Whether every size and the default size are exact (`exactSize`). */
  #exact = true;
  // The block and the segment that the last `#locate` found.
  #b = 0;
  #j = 0;

  /**
   * `segments` may arrive in any order. Where two overlap, the one that starts first keeps
   * the shared indexes (and, for equal starts, the one given first); the other is clipped.
   */
  constructor(count: number, defaultSize: number, segments: readonly AxisSegment[]) {
    this.count = count;
    this.defaultSize = defaultSize;
    const sorted = normalize(count, segments);
    this.#exact = exact(sorted, defaultSize) && count <= 2 ** 20;
    const size = this.#exact ? BLOCK : Math.max(1, sorted.length);
    const blocks: Block[] = [];
    for (let i = 0; i < sorted.length; i += size) {
      const segs = sorted.slice(i, i + size);
      blocks.push(blockOf(segs, i === 0 ? 0 : segs[0]!.first, defaultSize));
    }
    this.#setBlocks(blocks);
  }

  /** Sets the blocks, and the first index and the start offset of each one. */
  #setBlocks(blocks: readonly Block[]): void {
    const firsts: number[] = [];
    const starts: number[] = [];
    let start = 0;
    let end = 0;
    for (let b = 0; b < blocks.length; b += 1) {
      const block = blocks[b]!;
      start =
        b === 0 ? block.base * this.defaultSize : start + (block.base - end) * this.defaultSize;
      firsts.push(block.segs[0]!.first);
      starts.push(start);
      start += block.extent;
      end = block.segs[block.segs.length - 1]!.last + 1;
    }
    this.#blocks = blocks;
    this.#firsts = firsts;
    this.#starts = starts;
  }

  /**
   * Finds the last segment whose first index is at most `i`, into `#b` and `#j`. False when
   * there is none.
   */
  #locate(i: number): boolean {
    let lo = 0;
    let hi = this.#firsts.length - 1;
    let b = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.#firsts[mid]! <= i) {
        b = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    if (b < 0) return false;
    const segs = this.#blocks[b]!.segs;
    lo = 0;
    hi = segs.length - 1;
    let j = 0;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (segs[mid]!.first <= i) {
        j = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    this.#b = b;
    this.#j = j;
    return true;
  }

  /**
   * Finds the last segment that starts at or before `offset`, into `#b` and `#j`. False when there
   * is none. The starts ascend, so the block is the last one whose first segment does.
   */
  #locateOffset(offset: number): boolean {
    let lo = 0;
    let hi = this.#blocks.length - 1;
    let b = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.#startOf(mid, 0) <= offset) {
        b = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    if (b < 0) return false;
    lo = 0;
    hi = this.#blocks[b]!.segs.length - 1;
    let j = 0;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.#startOf(b, mid) <= offset) {
        j = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    this.#b = b;
    this.#j = j;
    return true;
  }

  /** The offset of the first index of segment `j` of block `b`. */
  #startOf(b: number, j: number): number {
    return this.#starts[b]! + this.#blocks[b]!.local[j]!;
  }

  /** The size of index `i`, in points. */
  sizeOf(i: number): number {
    if (!this.#locate(i)) return this.defaultSize;
    const s = this.#blocks[this.#b]!.segs[this.#j]!;
    return i <= s.last ? s.size : this.defaultSize;
  }

  /** The offset of the start of index `i` from the start of the axis, in points. */
  offsetOf(i: number): number {
    if (!this.#locate(i)) return i * this.defaultSize;
    const s = this.#blocks[this.#b]!.segs[this.#j]!;
    const start = this.#startOf(this.#b, this.#j);
    if (i <= s.last) return start + (i - s.first) * s.size;
    return start + (s.last - s.first + 1) * s.size + (i - s.last - 1) * this.defaultSize;
  }

  /** The length of the whole axis, in points. */
  get total(): number {
    return this.offsetOf(this.count);
  }

  /**
   * The index that holds `offset`: the last index whose start is at most `offset`, skipping
   * indexes of size 0. Offsets before the axis give 0, and offsets past it give the last index.
   */
  indexAt(offset: number): number {
    if (offset <= 0) return this.firstVisibleFrom(0);
    // Find the segment boundary at or before the offset, then step within the run.
    let base = 0;
    let baseOffset = 0;
    if (this.#locateOffset(offset)) {
      const s = this.#blocks[this.#b]!.segs[this.#j]!;
      const start = this.#startOf(this.#b, this.#j);
      const end = start + (s.last - s.first + 1) * s.size;
      if (offset < end && s.size > 0)
        return Math.min(s.first + Math.floor((offset - start) / s.size), s.last);
      base = s.last + 1;
      baseOffset = end;
    }
    if (this.defaultSize <= 0) return this.firstVisibleFrom(base);
    const i = base + Math.floor((offset - baseOffset) / this.defaultSize);
    return Math.min(i, this.count - 1);
  }

  /** The first index at or after `i` with a size above 0, or `i` when there is none. */
  private firstVisibleFrom(i: number): number {
    if (this.defaultSize > 0) return nextVisibleOf(this, i) ?? i;
    let at = i;
    for (;;) {
      const s = this.#locate(at) ? this.#blocks[this.#b]!.segs[this.#j]! : undefined;
      if (!s || at > s.last || s.size > 0) return at;
      if (s.last + 1 >= this.count) return i;
      at = s.last + 1;
    }
  }

  static {
    axisOf = (count, defaultSize, blocks, exact) => {
      const axis = new AxisIndex(count, defaultSize, []);
      axis.#setBlocks(blocks);
      axis.#exact = exact;
      return axis;
    };
    blocksOf = (axis) => axis.#blocks;
    exactOf = (axis) => axis.#exact;
    segmentSizeOf = (axis, i) => {
      if (!axis.#locate(i)) return undefined;
      const s = axis.#blocks[axis.#b]!.segs[axis.#j]!;
      return i <= s.last ? s.size : undefined;
    };
    nextVisibleOf = (axis, i) => {
      if (i >= axis.count) return undefined;
      if (axis.sizeOf(i) > 0) return i;
      // Every index of size 0 from `i` on starts at the offset of `i`, and so does the first
      // index above 0. So the last segment that starts there is that index, or ends the run.
      if (!axis.#locateOffset(axis.offsetOf(i))) return undefined;
      const s = axis.#blocks[axis.#b]!.segs[axis.#j]!;
      if (s.size > 0) return s.first > i ? s.first : undefined;
      return axis.defaultSize > 0 && s.last + 1 < axis.count ? s.last + 1 : undefined;
    };
  }
}

/**
 * The first index at or after `i` with a size above 0, or undefined when there is none. Hidden
 * segments that an edit left side by side in many blocks are passed in one search of the offsets,
 * so the cost does not grow with the hidden run. @internal Not on any entry.
 */
export function nextVisible(axis: AxisIndex, i: number): number | undefined {
  return nextVisibleOf(axis, i);
}

/**
 * The indexes with a size above 0, as ascending runs that are apart. The cost is the segments of
 * the axis, never its count. @internal Not on any entry.
 */
export function visibleRuns(axis: AxisIndex): { readonly first: number; readonly last: number }[] {
  const out: { first: number; last: number }[] = [];
  const add = (first: number, last: number, size: number) => {
    if (first > last || size <= 0) return;
    const run = out[out.length - 1];
    if (run && run.last === first - 1) run.last = last;
    else out.push({ first, last });
  };
  let next = 0;
  for (const { segs } of blocksOf(axis))
    for (const s of segs) {
      add(next, s.first - 1, axis.defaultSize);
      add(s.first, s.last, s.size);
      next = s.last + 1;
    }
  add(next, axis.count - 1, axis.defaultSize);
  return out;
}

/**
 * Whether every size of `axis` and its default size are exact (`exactSize`), over at most 2^20
 * indexes. Only such an axis is changed by `axisWithSizes` with answers that equal a new axis of
 * the same sizes exactly.
 */
export function axisIsExact(axis: AxisIndex): boolean {
  return exactOf(axis);
}

/**
 * Whether each change keeps the segment of its index: no segment where it gives the default size,
 * or a segment of the same size. Then `axisWithSizes` gives `axis` itself, on any axis, exact or
 * not. The cost is one search for each change, never a walk over the axis.
 */
export function axisKeepsSizes(axis: AxisIndex, changes: readonly AxisChange[]): boolean {
  return changes.every((c) => segmentSizeOf(axis, c.index) === c.size);
}

/**
 * The axis after `changes`, which ascend by index, once each, inside the axis. Each change sets
 * the size of one index, or gives it the default size. The new axis rebuilds the blocks that hold
 * an index whose size changes and shares every other block; with no such index, it is `axis`. The cost is in the changed indexes, their blocks
 * and one entry for each block. For an axis that is not `axisIsExact`, the answers can differ
 * from those of a new axis in the last bit.
 */
export function axisWithSizes(axis: AxisIndex, changes: readonly AxisChange[]): AxisIndex {
  let prev = -1;
  for (const c of changes) {
    if (!Number.isInteger(c.index) || c.index <= prev || c.index >= axis.count)
      throw new Error('the changes of an axis ascend, once each, inside the axis');
    if (c.size !== undefined && !(Number.isFinite(c.size) && c.size >= 0))
      throw new Error('a size of an axis is finite and not negative');
    prev = c.index;
  }
  const d = axis.defaultSize;
  // A change that keeps the segment of an index (no segment, or a segment of the same size)
  // changes no answer. A segment of the default size is not the same as no segment: with a
  // default size of 0, a hidden segment is skipped where a default index is not. The same axis
  // serves when no change is left.
  changes = changes.filter((c) => segmentSizeOf(axis, c.index) !== c.size);
  if (changes.length === 0) return axis;
  const blocks = blocksOf(axis);
  if (blocks.length === 0) {
    const segs = withPoints([], changes);
    const out: Block[] = [];
    for (let i = 0; i < segs.length; i += BLOCK) {
      const part = segs.slice(i, i + BLOCK);
      out.push(blockOf(part, i === 0 ? 0 : part[0]!.first, d));
    }
    countAxisCopy(out.length, segs.length, out.length);
    return axisOf(axis.count, d, out, exactAfter(axis, out, out));
  }
  // The block of each change: the last block whose first index is at most the index, else the
  // first block, whose base is at most every index that it can take. The changes ascend, so one
  // pass groups them against the first index of the next block, with no search.
  const out: Block[] = [];
  // The blocks that this change builds: only their sizes are read for the exactness.
  const built: Block[] = [];
  let written = 0;
  let c = 0;
  let at = changes[0]!.index;
  for (let b = 0; b < blocks.length; b += 1) {
    const block = blocks[b]!;
    const end = b + 1 < blocks.length ? blocks[b + 1]!.segs[0]!.first : Infinity;
    const from = c;
    while (at < end) {
      c += 1;
      at = c < changes.length ? changes[c]!.index : Infinity;
    }
    if (c === from) {
      out.push(block);
      continue;
    }
    const segs = withPoints(block.segs, changes.slice(from, c));
    written += segs.length;
    // An empty block goes; a block past `BLOCK_MAX` splits into blocks of `BLOCK`.
    const add = (k: Block) => {
      out.push(k);
      built.push(k);
    };
    if (segs.length <= BLOCK_MAX) {
      if (segs.length > 0) add(blockOf(segs, block.base, d));
      continue;
    }
    for (let i = 0; i < segs.length; i += BLOCK) {
      const part = segs.slice(i, i + BLOCK);
      add(blockOf(part, i === 0 ? block.base : part[0]!.first, d));
    }
  }
  countAxisCopy(built.length, written, out.length);
  return axisOf(axis.count, d, out, exactAfter(axis, built, out));
}

/**
 * Whether the axis of `blocks`, changed from `axis`, is exact (`axisIsExact`). From an exact
 * axis, each shared block is exact, so only the blocks that the change built are read. From any
 * other axis, the flag of each block is read: one entry for each block, never a size.
 */
function exactAfter(axis: AxisIndex, built: readonly Block[], blocks: readonly Block[]): boolean {
  if (!exactSize(axis.defaultSize) || axis.count > 2 ** 20) return false;
  return (exactOf(axis) ? built : blocks).every((k) => k.exact);
}

/**
 * Counts what `axisWithSizes` copied (`work-probe.ts`): the blocks that it built, their segments,
 * and the block references of the new axis. A block that splits counts each block that it
 * builds; a block that loses its last segment builds none.
 */
function countAxisCopy(blocks: number, segments: number, references: number): void {
  if (typeof __XLSX_SHIPPING__ === 'undefined') {
    countWork('rowAxisBlocksCopied', blocks);
    countWork('rowAxisSegmentsCopied', segments);
    countWork('rowAxisReferencesCopied', references);
  }
}

/**
 * `segs` with each index of `points` set to its size, or to the default size. A segment that
 * holds a changed index splits around it, and adjacent segments of one size join.
 */
function withPoints(segs: readonly AxisSegment[], points: readonly AxisChange[]): AxisSegment[] {
  const out: AxisSegment[] = [];
  const push = (first: number, last: number, size: number) => {
    const prev = out[out.length - 1];
    if (prev && prev.last + 1 === first && prev.size === size)
      out[out.length - 1] = { first: prev.first, last, size };
    else out.push({ first, last, size });
  };
  let c = 0;
  for (const s of segs) {
    for (; c < points.length && points[c]!.index < s.first; c += 1) {
      const p = points[c]!;
      if (p.size !== undefined) push(p.index, p.index, p.size);
    }
    let from = s.first;
    for (; c < points.length && points[c]!.index <= s.last; c += 1) {
      const p = points[c]!;
      if (p.index > from) push(from, p.index - 1, s.size);
      if (p.size !== undefined) push(p.index, p.index, p.size);
      from = p.index + 1;
    }
    if (from <= s.last) push(from, s.last, s.size);
  }
  for (; c < points.length; c += 1) {
    const p = points[c]!;
    if (p.size !== undefined) push(p.index, p.index, p.size);
  }
  return out;
}

/** Sort, clip to the axis, and drop the overlapping parts of later segments. */
function normalize(count: number, segments: readonly AxisSegment[]): AxisSegment[] {
  const valid = segments
    .map((s, order) => ({ ...s, order }))
    .filter(
      (s) =>
        Number.isInteger(s.first) &&
        Number.isInteger(s.last) &&
        s.first <= s.last &&
        s.last >= 0 &&
        s.first < count &&
        Number.isFinite(s.size) &&
        s.size >= 0
    )
    .map((s) => ({ ...s, first: Math.max(0, s.first), last: Math.min(count - 1, s.last) }))
    .sort((a, b) => a.first - b.first || a.order - b.order);
  const out: AxisSegment[] = [];
  let next = 0;
  for (const s of valid) {
    const first = Math.max(s.first, next);
    if (first > s.last) continue;
    const prev = out[out.length - 1];
    if (prev && prev.last + 1 === first && prev.size === s.size)
      out[out.length - 1] = { first: prev.first, last: s.last, size: s.size };
    else out.push({ first, last: s.last, size: s.size });
    next = s.last + 1;
  }
  return out;
}
