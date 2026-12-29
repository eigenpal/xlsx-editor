// The blocks of an axis index (`axis.ts`, change `workbook-action-performance`, task 2.3). A new
// axis answers as the flat list of segments that it replaced, for whole sizes, for exact
// fractions of a point (a zoom of the editor) and for inexact sizes, which stay in one block.
// An axis changed by `axisWithSizes` answers as a new axis of the same sizes, shares every block
// that no change touches, and counts what it copies.

import { describe, expect, test } from 'bun:test';
import { workProbeTestRecorder } from '../../store/work-probe.ts';
import {
  AxisIndex,
  axisIsExact,
  axisKeepsSizes,
  axisWithSizes,
  nextVisible,
  type AxisChange,
  type AxisSegment,
} from '../axis.ts';

/** A seeded generator (mulberry32): the same seed gives the same sequence on every machine. */
function random(seed: number): () => number {
  let a = seed >>> 0;
  return () => {
    a = (a + 0x6d2b79f5) >>> 0;
    let t = a;
    t = Math.imul(t ^ (t >>> 15), t | 1);
    t ^= t + Math.imul(t ^ (t >>> 7), t | 61);
    return ((t ^ (t >>> 14)) >>> 0) / 4294967296;
  };
}

/**
 * The axis index as one flat list of segments, as it was before the blocks: the reference that
 * a new axis must answer as. The same arithmetic in the same order.
 */
class FlatAxis {
  private readonly segments: readonly AxisSegment[];
  private readonly starts: readonly number[];
  constructor(
    readonly count: number,
    readonly defaultSize: number,
    segments: readonly AxisSegment[]
  ) {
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
    const sorted: AxisSegment[] = [];
    let next = 0;
    for (const s of valid) {
      const first = Math.max(s.first, next);
      if (first > s.last) continue;
      const prev = sorted[sorted.length - 1];
      if (prev && prev.last + 1 === first && prev.size === s.size)
        sorted[sorted.length - 1] = { first: prev.first, last: s.last, size: s.size };
      else sorted.push({ first, last: s.last, size: s.size });
      next = s.last + 1;
    }
    const starts: number[] = [];
    let offset = 0;
    next = 0;
    for (const s of sorted) {
      offset += (s.first - next) * defaultSize;
      starts.push(offset);
      offset += (s.last - s.first + 1) * s.size;
      next = s.last + 1;
    }
    this.segments = sorted;
    this.starts = starts;
  }
  private segmentAt(i: number): number {
    let lo = 0;
    let hi = this.segments.length - 1;
    let found = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.segments[mid]!.first <= i) {
        found = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    return found;
  }
  sizeOf(i: number): number {
    const k = this.segmentAt(i);
    const s = k < 0 ? undefined : this.segments[k]!;
    return s && i <= s.last ? s.size : this.defaultSize;
  }
  offsetOf(i: number): number {
    const k = this.segmentAt(i);
    if (k < 0) return i * this.defaultSize;
    const s = this.segments[k]!;
    const start = this.starts[k]!;
    if (i <= s.last) return start + (i - s.first) * s.size;
    return start + (s.last - s.first + 1) * s.size + (i - s.last - 1) * this.defaultSize;
  }
  get total(): number {
    return this.offsetOf(this.count);
  }
  indexAt(offset: number): number {
    if (offset <= 0) return this.firstVisibleFrom(0);
    let lo = 0;
    let hi = this.segments.length - 1;
    let k = -1;
    while (lo <= hi) {
      const mid = (lo + hi) >> 1;
      if (this.starts[mid]! <= offset) {
        k = mid;
        lo = mid + 1;
      } else hi = mid - 1;
    }
    let base = 0;
    let baseOffset = 0;
    if (k >= 0) {
      const s = this.segments[k]!;
      const start = this.starts[k]!;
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
  private firstVisibleFrom(i: number): number {
    let at = i;
    for (;;) {
      const k = this.segmentAt(at);
      const s = k < 0 ? undefined : this.segments[k]!;
      if (!s || at > s.last || s.size > 0) return at;
      if (s.last + 1 >= this.count) return i;
      at = s.last + 1;
    }
  }
}

type Answers = Pick<AxisIndex, 'sizeOf' | 'offsetOf' | 'indexAt' | 'total'>;

/** The answers at each index near a segment edge and at offsets around each start. */
function answers(axis: Answers, probes: readonly number[], count: number): unknown[] {
  const out: unknown[] = [axis.total, axis.indexAt(-1), axis.indexAt(0), axis.indexAt(1e12)];
  for (const i of probes) {
    if (i < 0 || i > count) continue;
    const o = axis.offsetOf(i);
    out.push(i, axis.sizeOf(i), o);
    for (const d of [-1, -0.25, 0, 0.25, 1, 13]) out.push(axis.indexAt(o + d));
  }
  return out;
}

/** The indexes next to each segment edge, and a few more. */
function probesOf(segments: readonly AxisSegment[], count: number): number[] {
  const set = new Set<number>([0, 1, count - 2, count - 1, count]);
  for (const s of segments)
    for (const i of [s.first - 1, s.first, s.first + 1, s.last - 1, s.last, s.last + 1]) set.add(i);
  return [...set].filter((i) => i >= 0 && i <= count).sort((a, b) => a - b);
}

type Sizes = 'whole' | 'pixels' | 'inexact';

/**
 * A random size: whole points, whole pixels at 96 pixels per inch (a multiple of 0.75 point,
 * exact), or a size that no binary fraction holds (a pixel at 120 pixels per inch, 0.6 point).
 */
function sizeOf(next: () => number, kind: Sizes): number {
  const k = Math.floor(next() * 40);
  return kind === 'whole' ? k : kind === 'pixels' ? k * 0.75 : k * 0.6;
}

/** Random segments: runs of one size, hidden runs, overlaps, and out-of-range runs. */
function randomSegments(next: () => number, count: number, n: number, kind: Sizes) {
  const out: AxisSegment[] = [];
  for (let k = 0; k < n; k += 1) {
    const first = Math.floor(next() * (count + 4)) - 2;
    const len = next() < 0.7 ? 1 : Math.floor(next() * 40);
    const size = next() < 0.2 ? 0 : sizeOf(next, kind);
    out.push({ first, last: first + len - 1, size });
  }
  return out;
}

describe('a new axis in blocks', () => {
  test('answers as the flat list, for whole, exact and inexact sizes', () => {
    for (const seed of [1, 2, 3, 4, 5, 6]) {
      const next = random(seed);
      for (const kind of ['whole', 'pixels', 'inexact'] as const) {
        for (const n of [0, 1, 31, 32, 33, 64, 65, 300]) {
          const count = 5000;
          const segments = randomSegments(next, count, n, kind);
          for (const d of [0, 15, 20.25, 14.4]) {
            const flat = new FlatAxis(count, d, segments);
            const axis = new AxisIndex(count, d, segments);
            const probes = probesOf(segments, count);
            expect({ seed, kind, n, d, a: answers(axis, probes, count) }).toEqual({
              seed,
              kind,
              n,
              d,
              a: answers(flat, probes, count),
            });
          }
        }
      }
    }
  });

  test('is exact when every size and the default size are binary fractions of a point', () => {
    const axisOf = (d: number, size: number, count = 100) =>
      new AxisIndex(count, d, [{ first: 2, last: 4, size }]);
    expect(axisIsExact(axisOf(15, 20))).toBe(true);
    expect(axisIsExact(axisOf(15, 20.5))).toBe(true);
    expect(axisIsExact(axisOf(15, 0.75))).toBe(true);
    expect(axisIsExact(axisOf(15, 0.6))).toBe(false);
    expect(axisIsExact(axisOf(15, 1 / 3))).toBe(false);
    expect(axisIsExact(axisOf(15, 2 ** 21))).toBe(false);
    expect(axisIsExact(axisOf(14.4, 20))).toBe(false);
    expect(axisIsExact(axisOf(15, 20, 2 ** 20 + 1))).toBe(false);
  });
});

describe('an axis changed by axisWithSizes', () => {
  test('answers as a new axis of the same sizes after seeded changes', () => {
    for (const seed of [11, 12, 13, 14, 15, 16, 17, 18]) {
      const next = random(seed);
      const count = 3000;
      const d = [15, 0, 20.25][seed % 3]!;
      // Whole points for even seeds, whole pixels at 96 pixels per inch for odd ones.
      const unit = seed % 2 === 0 ? 1 : 0.75;
      // The size of each index, as a model: undefined for the default.
      const model = new Map<number, number>();
      for (let k = 0; k < 400; k += 1) {
        const i = Math.floor(next() * count);
        model.set(i, next() < 0.2 ? 0 : Math.floor(next() * 40) * unit);
      }
      const segmentsOf = () =>
        [...model].map(([i, size]) => ({ first: i, last: i, size }) as AxisSegment);
      let axis = new AxisIndex(count, d, segmentsOf());
      for (let step = 0; step < 60; step += 1) {
        const changed = new Set<number>();
        const k = 1 + Math.floor(next() * (next() < 0.1 ? 120 : 6));
        while (changed.size < k) {
          // Near an existing index half of the time, so blocks split, empty and join.
          const near = next() < 0.5 && model.size > 0;
          const keys = near ? [...model.keys()] : [];
          const i = near
            ? Math.min(
                count - 1,
                Math.max(0, keys[Math.floor(next() * keys.length)]! + Math.floor(next() * 3) - 1)
              )
            : Math.floor(next() * count);
          changed.add(i);
        }
        const changes: AxisChange[] = [...changed]
          .sort((a, b) => a - b)
          .map((index) => {
            const r = next();
            const size = r < 0.3 ? undefined : r < 0.45 ? 0 : Math.floor(next() * 40) * unit;
            return { index, size };
          });
        for (const c of changes)
          if (c.size === undefined) model.delete(c.index);
          else model.set(c.index, c.size);
        axis = axisWithSizes(axis, changes);
        const fresh = new AxisIndex(count, d, segmentsOf());
        const probes = probesOf(segmentsOf(), count);
        expect({ seed, step, a: answers(axis, probes, count) }).toEqual({
          seed,
          step,
          a: answers(fresh, probes, count),
        });
        expect(axisIsExact(axis)).toBe(true);
      }
    }
  });

  test('shares the axis when no size changes, and copies only the changed block', () => {
    const probe = workProbeTestRecorder();
    const segments = Array.from({ length: 1000 }, (_, k) => ({
      first: 2 * k,
      last: 2 * k,
      size: 30,
    }));
    const axis = new AxisIndex(1_048_576, 15, segments);
    probe.reset();
    // A row that keeps its segment, and a row with no segment that stays without one.
    expect(
      axisWithSizes(axis, [
        { index: 10, size: 30 },
        { index: 11, size: undefined },
      ])
    ).toBe(axis);
    expect(probe.snapshot().rowAxisBlocksCopied).toBe(0);
    // A segment of the default size is a new segment, as in a new axis: it answers the same.
    const same = axisWithSizes(axis, [{ index: 13, size: 15 }]);
    expect(same).not.toBe(axis);
    expect(same.offsetOf(2000)).toBe(axis.offsetOf(2000));
    probe.reset();
    // One changed row: one block of 32 segments and one reference for each block.
    const out = axisWithSizes(axis, [{ index: 1000, size: 45 }]);
    const w = probe.snapshot();
    expect(w.rowAxisBlocksCopied).toBe(1);
    expect(w.rowAxisSegmentsCopied).toBe(32);
    expect(w.rowAxisReferencesCopied).toBe(Math.ceil(1000 / 32));
    expect(out.offsetOf(1001)).toBe(axis.offsetOf(1001) + 15);
    expect(out.offsetOf(999)).toBe(axis.offsetOf(999));
    // The previous axis keeps its answers.
    expect(axis.sizeOf(1000)).toBe(30);
  });

  test('reads the sizes of the changed block only, at any number of segments', () => {
    // `exactSize` reads a size through `Number.isInteger`: the calls count the sizes read.
    const isInteger = Number.isInteger;
    const reads = (run: () => void): number => {
      let calls = 0;
      Number.isInteger = (v: unknown) => {
        calls += 1;
        return isInteger(v);
      };
      try {
        run();
      } finally {
        Number.isInteger = isInteger;
      }
      return calls;
    };
    const edits: number[] = [];
    const noops: number[] = [];
    for (const n of [64, 256, 1024, 4096]) {
      const segments = Array.from({ length: n }, (_, i) => ({
        first: i,
        last: i,
        size: 15 + (i & 1),
      }));
      const axis = new AxisIndex(1_048_576, 17, segments);
      let out = axis;
      edits.push(reads(() => (out = axisWithSizes(axis, [{ index: 3, size: 24 }]))));
      expect(out.sizeOf(3)).toBe(24);
      expect(out.offsetOf(n)).toBe(axis.offsetOf(n) + 24 - 16);
      expect(axisIsExact(out)).toBe(true);
      noops.push(reads(() => expect(axisWithSizes(axis, [{ index: 3, size: 16 }])).toBe(axis)));
    }
    // The same reads at 64 and at 4096 segments: the 32 sizes of the rebuilt block, and a fixed
    // number for the change index, the default size and the new axis object. No size of a
    // shared block is read. Before each block kept its flag, the reads grew with the segments.
    expect(new Set(edits).size).toBe(1);
    expect(edits[0]!).toBeLessThanOrEqual(32 + 8);
    expect(noops).toEqual([1, 1, 1, 1]);
  });

  test('groups the changes by block in one pass: the index reads do not grow with the blocks', () => {
    const reads = (axis: AxisIndex, index: number): number => {
      let calls = 0;
      const change = {
        get index() {
          calls += 1;
          return index;
        },
        size: 22,
      };
      expect(axisWithSizes(axis, [change]).sizeOf(index)).toBe(22);
      return calls;
    };
    const first: number[] = [];
    const last: number[] = [];
    for (const n of [64, 256, 1024, 4096]) {
      const segments = Array.from({ length: n }, (_, i) => ({
        first: i,
        last: i,
        size: 15 + (i & 1),
      }));
      const axis = new AxisIndex(1_048_576, 17, segments);
      first.push(reads(axis, 0));
      last.push(reads(axis, n - 1));
    }
    // At the first and at the last segment, the same reads at 64 and at 4096 segments. The last
    // segment reads more inside its own block only. A search for the block of the change from
    // each block read more of them at the end of a longer axis.
    expect(new Set(first).size).toBe(1);
    expect(new Set(last).size).toBe(1);
    expect(last[0]!).toBeLessThanOrEqual(first[0]! + 2 * 32);
  });

  test('counts each block that it builds: a split counts each part, a removal none', () => {
    const probe = workProbeTestRecorder();
    const copied = (axis: AxisIndex, changes: AxisChange[]) => {
      probe.reset();
      const out = axisWithSizes(axis, changes);
      const w = probe.snapshot();
      return {
        blocks: w.rowAxisBlocksCopied,
        segments: w.rowAxisSegmentsCopied,
        references: w.rowAxisReferencesCopied,
        out,
      };
    };
    const many = Array.from({ length: 96 }, (_, index) => ({ index, size: 15 + (index % 2) }));
    // 96 segments from no segment, or from one segment: three blocks of 32 in both cases.
    const empty = copied(new AxisIndex(100, 13, []), many);
    const one = copied(new AxisIndex(100, 13, [{ first: 0, last: 0, size: 10 }]), many);
    for (const r of [empty, one]) {
      expect([r.blocks, r.segments, r.references]).toEqual([3, 96, 3]);
      expect(r.out.offsetOf(96)).toBe(48 * 15 + 48 * 16);
    }
    // The only segment goes back to the default size: no block is built and none is left.
    const removed = copied(new AxisIndex(100, 13, [{ first: 0, last: 0, size: 10 }]), [
      { index: 0, size: undefined },
    ]);
    expect([removed.blocks, removed.segments, removed.references]).toEqual([0, 0, 0]);
    expect(removed.out.offsetOf(1)).toBe(13);
  });

  test('keeps the exactness of an axis through changes of exact and inexact sizes', () => {
    const segments = Array.from({ length: 200 }, (_, i) => ({
      first: 3 * i,
      last: 3 * i,
      size: 20,
    }));
    const axis = new AxisIndex(1_048_576, 15, segments);
    expect(axisIsExact(axis)).toBe(true);
    // An inexact size makes the axis inexact; its block holds it.
    const inexact = axisWithSizes(axis, [{ index: 300, size: 0.6 }]);
    expect(axisIsExact(inexact)).toBe(false);
    // An exact change elsewhere keeps the inexact block: still inexact.
    expect(axisIsExact(axisWithSizes(inexact, [{ index: 3, size: 21 }]))).toBe(false);
    // The inexact size goes back to an exact one, or to the default: exact again.
    expect(axisIsExact(axisWithSizes(inexact, [{ index: 300, size: 20 }]))).toBe(true);
    expect(axisIsExact(axisWithSizes(inexact, [{ index: 300, size: undefined }]))).toBe(true);
    // A new inexact axis is one block: a change to an exact size makes it exact.
    const flat = new AxisIndex(100, 15, [{ first: 4, last: 4, size: 1 / 3 }]);
    expect(axisIsExact(flat)).toBe(false);
    expect(axisIsExact(axisWithSizes(flat, [{ index: 4, size: 2 }]))).toBe(true);
    // An inexact default size or too many indexes stay inexact through any change.
    const byDefault = new AxisIndex(100, 14.4, [{ first: 4, last: 4, size: 2 }]);
    expect(axisIsExact(axisWithSizes(byDefault, [{ index: 4, size: 3 }]))).toBe(false);
    const long = new AxisIndex(2 ** 20 + 1, 15, [{ first: 4, last: 4, size: 2 }]);
    expect(axisIsExact(axisWithSizes(long, [{ index: 4, size: 3 }]))).toBe(false);
    // Each changed axis answers as a new axis of its sizes.
    const changed = axisWithSizes(inexact, [{ index: 300, size: 20 }]);
    const fresh = new AxisIndex(1_048_576, 15, segments);
    for (const i of [0, 3, 299, 300, 301, 597, 598, 1000])
      expect([changed.offsetOf(i), changed.sizeOf(i)]).toEqual([
        fresh.offsetOf(i),
        fresh.sizeOf(i),
      ]);
  });

  test('axisKeepsSizes: each change keeps the segment of its index, on any axis', () => {
    // An inexact axis: the default size and a segment are no binary fraction of a point.
    const axis = new AxisIndex(100, 14.4, [
      { first: 2, last: 2, size: 0.6 },
      { first: 5, last: 5, size: 0 },
    ]);
    expect(axisIsExact(axis)).toBe(false);
    expect(axisKeepsSizes(axis, [])).toBe(true);
    expect(
      axisKeepsSizes(axis, [
        { index: 2, size: 0.6 },
        { index: 3, size: undefined },
        { index: 5, size: 0 },
      ])
    ).toBe(true);
    // A new size, a removed segment, or a segment of the default size where none was.
    expect(axisKeepsSizes(axis, [{ index: 2, size: 1.2 }])).toBe(false);
    expect(axisKeepsSizes(axis, [{ index: 5, size: undefined }])).toBe(false);
    expect(axisKeepsSizes(axis, [{ index: 3, size: 14.4 }])).toBe(false);
    // When it holds, axisWithSizes gives the same axis.
    expect(axisWithSizes(axis, [{ index: 2, size: 0.6 }])).toBe(axis);
  });

  test('refuses changes out of order, outside the axis, or with an invalid size', () => {
    const axis = new AxisIndex(100, 15, []);
    for (const changes of [
      [
        { index: 5, size: 1 },
        { index: 5, size: 2 },
      ],
      [
        { index: 6, size: 1 },
        { index: 5, size: 2 },
      ],
      [{ index: 100, size: 1 }],
      [{ index: -1, size: 1 }],
      [{ index: 1.5, size: 1 }],
      [{ index: 1, size: -1 }],
      [{ index: 1, size: Number.NaN }],
    ])
      expect(() => axisWithSizes(axis, changes)).toThrow();
  });
});

describe('the next index that shows', () => {
  /** The answer of a walk over every index. */
  const walked = (axis: AxisIndex, i: number): number | undefined => {
    for (let k = i; k < axis.count; k += 1) if (axis.sizeOf(k) > 0) return k;
    return undefined;
  };

  test('is the answer of a walk, on a new axis and after hides and shows', () => {
    const count = 400;
    for (const seed of [11, 12, 13, 14]) {
      const next = random(seed);
      for (const kind of ['whole', 'pixels', 'inexact'] as const)
        for (const d of [0, 15, 14.4]) {
          let axis = new AxisIndex(count, d, randomSegments(next, count, 90, kind));
          for (let step = 0; step < 4; step += 1) {
            for (let i = 0; i <= count; i += 1)
              expect([seed, kind, d, step, i, nextVisible(axis, i)]).toEqual([
                seed,
                kind,
                d,
                step,
                i,
                walked(axis, i),
              ]);
            // A long run hides, then some of its rows show again.
            const from = Math.floor(next() * 200);
            const changes = Array.from({ length: 150 }, (_, k) => ({
              index: from + k,
              size: next() < 0.04 ? undefined : 0,
            }));
            axis = axisWithSizes(axis, changes);
          }
        }
    }
  });

  test('passes a run that an edit hid in many blocks in one search', () => {
    // 200,000 rows of two heights are 6,250 blocks. Hidden by an edit, each block keeps its own
    // hidden segment, so a walk from block to block would take 6,250 steps for each call.
    const n = 200_000;
    const heights = Array.from({ length: n }, (_, i) => ({
      first: i,
      last: i,
      size: 15 + (i & 1),
    }));
    const hidden = axisWithSizes(
      new AxisIndex(1_048_576, 17, heights),
      heights.map((h) => ({ index: h.first, size: 0 }))
    );
    let sum = 0;
    for (let k = 0; k < 500_000; k += 1) sum += nextVisible(hidden, 1)! + hidden.indexAt(0);
    expect(sum).toBe(500_000 * 2 * n);
  });
});
