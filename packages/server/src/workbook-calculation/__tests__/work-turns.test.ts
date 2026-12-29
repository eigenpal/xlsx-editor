/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The turns of large x:f formulas (CT_CellFormula, ECMA-376 Part 1, 18.3.1.40) over several
// requests. A formula that starts again in each request must not take the steps of another one.
import { expect, test } from 'bun:test';
import { c } from '../../../../../scripts/fixtures/builder.ts';
import { MAX_RUN_STEPS } from '../../formula-engine/engine-limits';
import { blocked, book, circular, f, HUGE, line, n, refused, value } from './costly-book';

test('a volatile total does not take the steps of a refused one in each request', () => {
  // Together D1 and E1 need more than one run. Only E1 can keep its result.
  for (const text of ['COSTLY(A1)*(NOW()>0)', 'COSTLY(A1,C1)', 'IF(COSTLY(A1)>0,F1,0)']) {
    const s = book(
      line(1, [
        c('A1', 110_000),
        c('B1', 120_000),
        f('C1', 'NOW()*0'),
        f('D1', text),
        f('E1', 'COSTLY(B1)'),
        f('F1', 'IF(NOW()>0,D1,0)'),
      ])
    );
    s.run({ now: 1 });
    const first = s.read('D1');
    expect(first).toEqual(text.startsWith('IF') ? circular : n(110_000));
    expect(s.read('E1')).toEqual(refused());
    // E1 can have one run for itself. After that, both stand.
    for (let i = 2; i < 6; i++) {
      const run = s.run({ retry: true, now: i });
      expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      expect(s.read('E1')).toEqual(n(120_000));
      expect(s.read('D1')).toEqual(i > 2 ? first : refused());
    }
  }
});

test('two volatile totals that do not fit together leave a turn for the others', () => {
  const s = book(
    line(1, [
      ...[c('A1', 110_000), c('B1', 120_000)],
      ...['C1', 'E1'].map((ref) => f(ref, 'COSTLY(A1)*(NOW()>0)')),
      ...['D1', 'F1'].map((ref) => f(ref, 'COSTLY(B1)')),
    ])
  );
  s.run({ now: 1 });
  for (let i = 0; i < 6; i++) {
    expect(s.run({ retry: true, now: 1 }).steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    if (i < 2) continue;
    expect(['D1', 'F1'].map(s.read)).toEqual([n(120_000), n(120_000)]);
    // One run holds only one of the volatile totals.
    expect(['C1', 'E1'].map(s.read)).toEqual([n(110_000), refused()]);
  }
});

test('an edit that makes a formula small enough gives it a turn before a volatile one', () => {
  const s = book(
    line(1, [
      ...[c('A1', 95_000), c('B1', HUGE)],
      ...[f('C1', 'COSTLY(A1)*(NOW()>0)'), f('D1', 'COSTLY(B1)')],
    ])
  );
  for (let i = 0; i < 6; i++) s.run({ retry: true, now: 1 });
  expect(['C1', 'D1'].map(s.read)).toEqual([n(95_000), refused()]);
  s.set(value('B1', 110_000));
  for (let i = 0; i < 2; i++) s.run({ retry: true, now: 1 });
  expect(['C1', 'D1'].map(s.read)).toEqual([n(95_000), n(110_000)]);
});

test('a finished total with a refused input does not run again in each request', () => {
  // D1 never fits, so E1 has no value although its own call does.
  const s = book(
    line(1, [
      ...[c('A1', HUGE), c('B1', 110_000), c('C1', 150_000)],
      ...[f('D1', 'COSTLY(A1)'), f('E1', 'IF(COSTLY(B1)>0,D1,0)'), f('F1', 'COSTLY(C1)')],
    ])
  );
  const settle = () => {
    let requests = 1;
    while (s.run({ retry: true }).steps > 100) expect(++requests).toBeLessThan(8);
  };
  settle();
  const current = () => ['D1', 'E1', 'F1'].map(s.read);
  expect(current()).toEqual([refused(), blocked('D1'), n(150_000)]);
  s.set(value('C1', 150_001));
  settle();
  expect(current()).toEqual([refused(), blocked('D1'), n(150_001)]);
  // A first value of the input reaches the reader.
  s.set(value('A1', 40));
  settle();
  expect(current()).toEqual([n(40), n(40), n(150_001)]);
});

test('a refused formula that never fits leaves a volatile one its result', () => {
  const s = book(
    line(1, [
      c('A1', 110_000),
      c('B1', HUGE),
      f('C1', 'COSTLY(A1)*(NOW()>0)'),
      f('D1', 'COSTLY(B1)'),
      f('E1', 'COSTLY(B1)'),
    ])
  );
  s.run({ now: 1 });
  let missing = 0;
  for (let i = 0; i < 12; i++) {
    s.run({ retry: true, now: 1 });
    const known = s.read('C1')?.kind === 'number';
    if (!known) missing++;
    // Two formulas have at most two turns each.
    if (i >= 8) expect(known).toBe(true);
  }
  expect(missing).toBeLessThanOrEqual(4);
  expect(s.read('D1')).toEqual(refused());
});

test('a refused call gets its turn when a volatile formula is not one of its inputs', () => {
  // READING stops at B1 in the first run, so C1 is only a possible read. It has a value later.
  for (const [reads, last] of [
    ['B1:B2,A1', 150_010],
    ['B1:C1,A1', 150_011],
  ] as const) {
    const s = book(
      line(1, [
        c('A1', 10),
        c('B1', 150_000),
        f('C1', '1+NOW()*0'),
        f('D1', 'COSTLY(E1)*(NOW()>0)'),
        c('E1', 100_000),
        f('F1', `READING(${reads})`),
      ])
    );
    for (let i = 0; i < 5; i++) s.run({ retry: true, now: 1 });
    expect([reads, s.read('F1')?.kind]).toEqual([
      reads,
      reads.includes('C1') ? 'unsupported' : 'number',
    ]);
    if (s.read('F1')?.kind === 'number') expect(s.read('F1')).toEqual(n(last));
    expect(s.read('D1')).toEqual(n(100_000));
  }
});

test('a cycle that a later pass finds does not take the same steps in each request', () => {
  // C1 uses most of the first run, so E1 is refused and its read of D1 is not known. The next
  // one calculates E1 again, and finds the cycle after it. F1 needs those steps.
  const s = book(
    line(1, [
      c('A1', 110_000),
      c('B1', 150_000),
      f('C1', 'COSTLY(A1)'),
      f('D1', 'IF(A1>0,E1,0)'),
      f('E1', 'IF(COSTLY(A1)>0,D1,0)'),
      f('F1', 'COSTLY(B1)'),
    ])
  );
  s.run();
  // The second request finds the cycle, but it cannot calculate E1 again to prove it.
  s.run({ retry: true });
  expect(s.read('E1')).toEqual(refused());
  let requests = 2;
  while (s.run({ retry: true }).steps) expect(++requests).toBeLessThan(6);
  expect(['C1', 'D1', 'E1', 'F1'].map(s.read)).toEqual([
    n(110_000),
    circular,
    circular,
    n(150_000),
  ]);
  // An edit can still end the cycle.
  s.set(value('A1', 0));
  s.run({ retry: true });
  expect(s.read('D1')).toEqual(n(0));
});

test('a later pass keeps a finished large member of a cycle', () => {
  // The first pass finishes E1 and G1, and the next one finds that they are in a cycle.
  const s = book(
    line(1, [
      c('A1', 45_000),
      c('B1', 150_000),
      f('C1', 'COSTLY(B1)'),
      f('D1', 'IF(A1>0,E1,0)'),
      f('E1', 'IF(COSTLY(A1)>0,G1,0)'),
      f('F1', 'COSTLY(B1)'),
      f('G1', 'IF(COSTLY(A1)>0,D1,0)'),
    ])
  );
  s.run();
  s.run({ retry: true });
  expect(s.run({ retry: true }).steps).toBeLessThan(140_000);
  expect(s.read('E1')).toEqual(circular);
});

/** Over-limit formulas in C2, D2 and so on, after a volatile total in A2 with its reader B2. */
function crowd(cost: number, count: number, more: readonly string[] = []) {
  const cols = Array.from({ length: count }, (_, i) => String.fromCharCode(67 + i));
  const s = book(
    line(1, [c('A1', cost), c('B1', HUGE), ...more.slice(0, 1)]) +
      line(2, [
        f('A2', 'COSTLY(A1)*(NOW()>0)'),
        f('B2', 'A2+1'),
        ...cols.map((col) => f(col + '2', 'COSTLY(B1)')),
        ...more.slice(1),
      ])
  );
  /** Whether each of the next requests has the volatile total. */
  const requests = (times: number) =>
    Array.from({ length: times }, () => {
      const run = s.run({ retry: true, now: 1 });
      expect(run.steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
      const total = s.read('A2');
      const known = total?.kind === 'number';
      expect(total).toEqual(known ? n(cost) : refused());
      expect(s.read('B2')).toEqual(known ? n(cost + 1) : blocked('A2'));
      return known;
    });
  return { ...s, cols, requests };
}
const missing = (known: readonly boolean[]) => known.filter((has) => !has).length;
/** The most requests one after the other without the volatile total. */
function longest(known: readonly boolean[]) {
  let most = 0;
  let now = 0;
  for (const has of known) most = Math.max(most, (now = has ? 0 : now + 1));
  return most;
}

test('formulas that never fit take a volatile total only in every second request', () => {
  for (const cost of [20_000, 110_000])
    for (const count of [1, 3, 12]) {
      const s = crowd(cost, count);
      const check = (known: readonly boolean[]) => {
        // Each one needs one request for itself. After those, the total always stands.
        expect([cost, count, missing(known)]).toEqual([cost, count, count]);
        expect(longest(known)).toBe(1);
        expect(known.slice(2 * count).every(Boolean)).toBe(true);
        for (const col of s.cols) expect(s.read(col + '2')).toEqual(refused());
      };
      check(s.requests(2 * count + 4));
      s.set(value('B1', HUGE + 5));
      check(s.requests(2 * count + 4));
    }
});

test('formulas that never fit do not starve one that fits only alone', () => {
  // With the volatile total, a request has too few steps for M2. Without it, M2 fits.
  const s = crowd(20_000, 6, [c('C1', 185_000), f('M2', 'COSTLY(C1)')]);
  const known: boolean[] = [];
  let gained = false;
  for (let i = 0; i < 16; i++) {
    const had = s.read('M2')?.kind === 'number';
    known.push(...s.requests(1));
    // Only a new result lets the refused formulas have the next request too.
    if (!known[i] && i && !known[i - 1]) expect(gained).toBe(true);
    gained = !had && s.read('M2')?.kind === 'number';
  }
  expect(s.read('M2')).toEqual(n(185_000));
  // One request for each of the seven.
  expect(missing(known)).toBe(7);
  expect(known.slice(14)).toEqual([true, true]);
  s.set(value('C1', 185_001));
  const after = s.requests(4);
  expect(s.read('M2')).toEqual(n(185_001));
  expect(missing(after)).toBe(1);
});

test('a volatile formula that never fits does not keep the turn of a refused one', () => {
  const s = book(
    line(1, [
      ...[c('A1', HUGE), c('B1', 190_000), c('C1', 20_000)],
      ...[f('D1', 'COSTLY(A1)*(NOW()>0)'), f('E1', 'COSTLY(B1)')],
      f('F1', 'COSTLY(C1)*(NOW()>0)'),
    ])
  );
  for (let i = 0; i < 8; i++) s.run({ retry: true, now: 1 });
  expect(['D1', 'E1', 'F1'].map(s.read)).toEqual([refused(), n(190_000), n(20_000)]);
});

test('a cancelled request or a request for another cell takes no turn', () => {
  const s = crowd(20_000, 2, [c('C1', 7), f('P2', 'PLAIN(C1)')]);
  expect(s.requests(2)).toEqual([true, false]);
  // The next request belongs to the volatile total. These do not use that turn.
  expect(s.setup({ retry: true, now: 1 }).results.size).toBeGreaterThan(0);
  s.run({ ...s.targets('P2'), forceTargets: true, retry: true, now: 1 });
  expect(s.read('P2')).toEqual(n(7));
  expect(s.requests(4)).toEqual([true, false, true, true]);
});

test('a refused formula keeps its known reads, so it does not start before its input again', () => {
  // A refused call never reports its range, so the trace of A2 has no F2 then. A2 must still wait
  // for F2. Else each request spends the steps of B2 on A2 before it finds that F2 has no value.
  for (const [reads, total] of [
    ['COSTLY(F2)', 'IF(A3>0,COSTLY(C1),COSTLY(B1))'],
    ['READING(F2:G2)', 'IF(A3>0,COSTLY(C1),COSTLY(B1))'],
    ['F2', 'IF(A3>0,0,COSTLY(B1))'],
  ] as const) {
    const s = book(
      line(1, [c('A1', 105_249), c('B1', 165_399), c('C1', 165_288)]) +
        line(2, [
          f('A2', `${reads}+${total}`),
          f('B2', 'COSTLY(B1)'),
          f('F2', 'COSTLY(A1)+COSTLY(A1)'),
          c('G2', 3),
        ]) +
        line(3, [c('A3', 0)])
    );
    const calculate = (times: number) => {
      for (let i = 0; i < times; i++)
        expect(s.run({ retry: true }).steps).toBeLessThanOrEqual(MAX_RUN_STEPS);
    };
    calculate(3);
    expect([reads, s.read('B2')]).toEqual([reads, n(165_399)]);
    calculate(3);
    expect(s.read('A2')).toEqual(blocked('F2'));
    expect(s.run({ retry: true }).steps).toBeLessThan(100);
    s.set(value('B1', 165_400));
    calculate(3);
    expect([reads, s.read('B2')]).toEqual([reads, n(165_400)]);
    // A first result of the input reaches A2.
    s.set(value('A1', 10), value('B1', 40));
    calculate(3);
    const input = reads === 'READING(F2:G2)' ? 23 : 20;
    expect(['A2', 'B2', 'F2'].map(s.read)).toEqual([n(input + 40), n(40), n(20)]);
  }
});

test('the kept reads of a refused formula do not hide or invent a cycle', () => {
  // A2 stops at F2, which has no value, so it does not read G2. G2 reads A2.
  const s = book(
    line(1, [c('A1', 105_249), c('B1', 165_399)]) +
      line(2, [
        f('A2', 'READING(F2:G2)+IF(A3>0,0,COSTLY(B1))'),
        f('B2', 'COSTLY(B1)'),
        f('F2', 'COSTLY(A1)+COSTLY(A1)'),
        f('G2', 'A2+1'),
      ]) +
      line(3, [c('A3', 0)])
  );
  for (let i = 0; i < 8; i++) s.run({ retry: true });
  expect(['A2', 'B2', 'G2'].map(s.read)).toEqual([blocked('F2'), n(165_399), blocked('A2')]);
  // With a value in F2, A2 reads G2, and the cycle is real.
  s.set(value('A1', 10));
  for (let i = 0; i < 4; i++) s.run({ retry: true });
  expect(['A2', 'F2', 'G2'].map(s.read)).toEqual([circular, n(20), circular]);
  s.set(value('G2', 4));
  for (let i = 0; i < 4; i++) s.run({ retry: true });
  expect(s.read('A2')).toEqual(n(24 + 165_399));
});

test('the old reads of a refused formula do not tie it to a volatile one', () => {
  // The edit of A3 selects B1, which fits only alone. The known read of F2 is old then.
  const s = book(
    line(1, [c('B1', 188_000), c('C1', 5000), c('D1', 20_000)]) +
      line(2, [f('A2', 'COSTLY(C1)+IF(A3>0,F2+1,COSTLY(B1))'), f('F2', 'COSTLY(D1)*(NOW()>0)')]) +
      line(3, [c('A3', 1)])
  );
  s.run({ now: 1 });
  expect(s.read('A2')).toEqual(n(25_001));
  s.set(value('A3', 0));
  for (let i = 0; i < 3; i++) s.run({ retry: true, now: 1 });
  expect(['A2', 'F2'].map(s.read)).toEqual([n(193_000), n(20_000)]);
});

test('a volatile reader of a refused formula leaves a turn for the other ones', () => {
  // E1 reads D1, which never fits. So E1 has no value, but uses its steps in each request.
  for (const reader of ['READING(C1:D1)+NOW()*0', 'COSTLY(C1)*(NOW()>0)+D1']) {
    const s = book(
      line(1, [
        ...[c('A1', 165_490), c('B1', HUGE), f('C1', 'READING(A1)'), f('D1', 'COSTLY(B1)')],
        ...[f('E1', reader), c('G1', HUGE), f('H1', 'READING(G1)')],
      ])
    );
    const calculate = (times: number) => {
      for (let i = 0; i < times; i++) s.run({ retry: true, now: 1 });
      expect(s.read('E1')?.kind).toBe('unsupported');
      return ['C1', 'H1'].map(s.read);
    };
    expect(calculate(10)).toEqual([n(165_490), refused('READING')]);
    for (const cost of [165_000, 165_001]) {
      s.set(value('G1', cost), value('B1', HUGE + cost));
      expect(calculate(5)).toEqual([n(165_490), n(cost)]);
    }
  }
});
