/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The overlap check of shared formula master ranges (`CT_CellFormula`, ECMA-376 Part 1,
// 18.3.1.40: master cell references on the same sheet shall not overlap) is a generator of the
// sheet reader. Each step comes before a bounded chunk of work, the graph budget charges each
// step, and a build that stops at any step can be retried to a complete index. Each workbook is
// a small synthetic fixture.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, row } from '../../../../../scripts/fixtures/builder.ts';
import { connectedInputs } from '../../workbook-calculation/bindings';
import { GraphBudget } from '../../workbook-calculation/budget';
import { buildDependencies } from '../../workbook-calculation/dependency-index';
import type { CellArea } from '../../formula-engine/source';
import { overlapSteps, STEP_ENTRIES, STEP_UNITS } from '../area-overlap';
import { openWorkbookSnapshot } from '../snapshot';

const MAX_ROWS = 1_048_576;
const MAX_COLS = 16_384;

/** Runs the check to its end and gives its result and its step count. */
function drive(areas: readonly CellArea[]): { overlap: boolean; steps: number } {
  const steps = overlapSteps(areas.map((area) => ({ area })));
  for (let n = 0; ; n += 1) {
    const next = steps.next();
    if (next.done) return { overlap: next.value, steps: n };
  }
}

const meet = (a: CellArea, b: CellArea) =>
  a.top <= b.bottom && b.top <= a.bottom && a.left <= b.right && b.left <= a.right;
const pairwise = (areas: readonly CellArea[]) =>
  areas.some((a, i) => areas.some((b, j) => j > i && meet(a, b)));

/** A deterministic list of ranges: small cells and spans, whole rows and whole columns. */
function list(seed: number, n: number): CellArea[] {
  let x = seed;
  const next = (m: number) => {
    x = (x * 1103515245 + 12345) % 2147483648;
    return x % m;
  };
  return Array.from({ length: n }, () => {
    const kind = next(10);
    if (kind === 0) {
      const col = next(40);
      return { top: 0, bottom: MAX_ROWS - 1, left: col, right: col + next(2) };
    }
    if (kind === 1) {
      const r = next(400);
      return { top: r, bottom: r + next(2), left: 0, right: MAX_COLS - 1 };
    }
    const top = next(400);
    const left = next(40);
    return { top, bottom: top + next(3), left, right: left + next(3) };
  });
}

describe('the result', () => {
  test('agrees with a pairwise check on 400 deterministic lists', () => {
    let overlapping = 0;
    for (let seed = 1; seed <= 400; seed += 1) {
      const areas = list(seed, 1 + (seed % 24));
      const want = pairwise(areas);
      overlapping += want ? 1 : 0;
      expect([seed, drive(areas).overlap]).toEqual([seed, want]);
    }
    expect(overlapping).toBeGreaterThan(50);
    expect(overlapping).toBeLessThan(350);
  });

  test('edge cases: none, one, side by side, corners, nesting and the grid edges', () => {
    const cell = (top: number, left: number, bottom = top, right = left) => ({
      top,
      left,
      bottom,
      right,
    });
    expect(drive([]).overlap).toBe(false);
    expect(drive([cell(0, 0, MAX_ROWS - 1, MAX_COLS - 1)]).overlap).toBe(false);
    expect(drive([cell(0, 0, 1, 1), cell(2, 0, 3, 1), cell(0, 2, 3, 2)]).overlap).toBe(false);
    expect(drive([cell(0, 0, 1, 1), cell(1, 1, 2, 2)]).overlap).toBe(true);
    expect(drive([cell(0, 0, 9, 9), cell(4, 4)]).overlap).toBe(true);
    expect(drive([cell(4, 4), cell(0, 0, 9, 9)]).overlap).toBe(true);
    expect(drive([cell(5, 5), cell(5, 5)]).overlap).toBe(true);
    const last = cell(MAX_ROWS - 1, MAX_COLS - 1);
    expect(drive([cell(0, 0), last]).overlap).toBe(false);
    expect(drive([cell(0, MAX_COLS - 1, MAX_ROWS - 1, MAX_COLS - 1), last]).overlap).toBe(true);
  });
});

describe('the steps', () => {
  /** Ranges whose property reads are counted. */
  function counted(areas: readonly CellArea[]) {
    const reads = { n: 0 };
    const proxies = areas.map(
      (a) =>
        new Proxy(a, {
          get(target, key) {
            reads.n += 1;
            return Reflect.get(target, key);
          },
        })
    );
    return { reads, masters: proxies.map((area) => ({ area })) };
  }
  // One column of single cells, as in a column of one-cell groups.
  const column = (n: number) =>
    Array.from({ length: n }, (_, i) => ({ top: n - 1 - i, bottom: n - 1 - i, left: 1, right: 1 }));
  /** The steps of collection, ordering and construction, before the first range check. */
  const before = (n: number, span: number) => {
    let size = 1;
    while (size < span) size *= 2;
    const chunk = Math.ceil(n / STEP_UNITS);
    return chunk + Math.ceil(Math.log2(n)) * chunk + Math.ceil((4 * size) / STEP_ENTRIES);
  };

  test('each step comes before at most 2 * STEP_UNITS range reads', () => {
    for (const n of [2, 31, 33, 128, 1000]) {
      const { reads, masters } = counted(column(n));
      const steps = overlapSteps(masters);
      let most = 0;
      let count = 0;
      for (;;) {
        const from = reads.n;
        const next = steps.next();
        most = Math.max(most, reads.n - from);
        if (next.done) {
          expect(next.value).toBe(false);
          break;
        }
        count += 1;
      }
      expect(most).toBeLessThanOrEqual(2 * STEP_UNITS);
      // Collection, ordering, construction and one step for each range of the sweep.
      expect(count).toBe(before(n, 1) + n);
    }
  });

  test('a check stopped just before its first range check reads no range there, and a new check finishes', () => {
    const n = 128;
    const { reads, masters } = counted(column(n));
    const steps = overlapSteps(masters);
    for (let i = 0; i < before(n, 1); i += 1) expect(steps.next().done).toBe(false);
    const sorted = reads.n;
    // The next resume would begin the sweep; the caller stops here instead.
    expect(steps.return(true)).toEqual({ done: true, value: true });
    expect(reads.n).toBe(sorted);
    expect(drive(column(n))).toEqual({ overlap: false, steps: before(n, 1) + n });
  });

  test('an overlap ends the sweep early, and a wide span costs at most 256 construction steps', () => {
    const wide = [
      { top: 0, bottom: 0, left: 0, right: MAX_COLS - 1 },
      { top: 0, bottom: 0, left: 5, right: 5 },
      ...column(100).map((a) => ({ ...a, top: a.top + 10, bottom: a.bottom + 10 })),
    ];
    const { overlap, steps } = drive(wide);
    expect(overlap).toBe(true);
    const sweepStart = before(wide.length, MAX_COLS);
    expect(Math.ceil((4 * MAX_COLS) / STEP_ENTRIES)).toBeLessThanOrEqual(256);
    expect(steps).toBe(sweepStart + 2);
  });
});

describe('the graph budget charges the check', () => {
  /** `n` formulas in column B, as one-cell shared groups or as ordinary formulas. */
  function inputs(n: number, shared: boolean) {
    const rows = Array.from({ length: n }, (_, i) =>
      row(i + 1, [
        `<c r="B${i + 1}"><f${shared ? ` t="shared" si="${i}" ref="B${i + 1}"` : ''}>1</f><v>0</v></c>`,
      ])
    ).join('');
    const opened = openWorkbookSnapshot(buildXlsx({ sheets: [{ name: 'Inputs', rows }] }));
    if (!opened.ok) throw new Error(opened.refusal);
    return connectedInputs(opened.snapshot);
  }
  function build(source: ReturnType<typeof inputs>, budget: GraphBudget): string {
    try {
      for (const _ of buildDependencies(source, ['Inputs'] as never, budget));
      return 'ok';
    } catch (e) {
      return (e as Error).message;
    }
  }
  const total = (source: ReturnType<typeof inputs>) => {
    const budget = new GraphBudget();
    expect(build(source, budget)).toBe('ok');
    return budget.work();
  };

  /**
   * A retry reads the same formulas and references as a cold build, with every formula
   * available. The snapshot keeps the sorted cell keys of a stopped read, so a retry can cost
   * fewer visits, never more.
   */
  function complete(
    source: ReturnType<typeof inputs>,
    retry: GraphBudget,
    full: ReturnType<GraphBudget['work']>
  ) {
    const work = retry.work();
    expect({ ...work, visits: 0 }).toEqual({ ...full, visits: 0 });
    expect(work.visits).toBeLessThanOrEqual(full.visits);
    const places = Array.from(source.source.formulas());
    expect([places.length, places.every((p) => p.available)]).toEqual([full.formulas, true]);
  }

  test('the shared groups cost the steps of the check more than ordinary formulas', () => {
    for (const n of [32, 128]) {
      const plain = total(inputs(n, false));
      const shared = total(inputs(n, true));
      expect(shared.formulas).toBe(n);
      expect(shared.visits - plain.visits).toBe(before(n) + n);
    }
    function before(n: number) {
      const chunk = Math.ceil(n / STEP_UNITS);
      return chunk + Math.ceil(Math.log2(n)) * chunk + 1;
    }
  });

  test('a build stopped at any visit limit stops, and a retry gives the complete index', () => {
    const n = 64;
    const full = total(inputs(n, true));
    for (let cap = 0; cap < full.visits; cap += 5) {
      const source = inputs(n, true);
      expect([cap, build(source, new GraphBudget({ visits: cap }))]).toEqual([cap, 'visits']);
      const retry = new GraphBudget();
      expect([cap, build(source, retry)]).toEqual([cap, 'ok']);
      complete(source, retry, full);
    }
  }, 30_000);

  test('a cancellation during the build stops it, and a retry gives the complete index', () => {
    const n = 400;
    const full = total(inputs(n, true));
    for (let at = 256; at < full.visits; at += 256) {
      const source = inputs(n, true);
      // The signal reads the visits of the budget that it is given to.
      const owner: { budget?: GraphBudget } = {};
      const signal = {
        get aborted() {
          return (owner.budget?.visits ?? 0) >= at;
        },
      } as AbortSignal;
      const budget = (owner.budget = new GraphBudget({}, signal));
      expect([at, build(source, budget)]).toEqual([at, 'cancelled']);
      expect(budget.visits).toBeLessThanOrEqual(at + 2048);
      const retry = new GraphBudget();
      expect([at, build(source, retry)]).toEqual([at, 'ok']);
      complete(source, retry, full);
    }
  }, 30_000);
});
