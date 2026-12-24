/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
import { describe, expect, test } from 'bun:test';
import { formatCellRef, parseCellRef } from '@xlsx-editor.dev/core/store';
import { memorySource, type MemorySheet } from '../../formula-engine/__tests__/memory-source';
import { GraphBudget } from '../budget';
import { buildDependencies } from '../dependency-index';
import { schedule, type OrderRequest, type CalculationStep } from '../order';

function finish<T>(job: Generator<void, T>): T {
  let result = job.next();
  while (!result.done) result = job.next();
  return result.value;
}

function graph(sheets: MemorySheet[], budget = new GraphBudget()) {
  const source = memorySource(sheets);
  const index = finish(
    buildDependencies(
      { source },
      sheets.map((s) => s.name),
      budget
    )
  );
  const dirty = new Set<number>();
  index.forEach(budget, (id) => dirty.add(id));
  function id(key: string) {
    const [sheet, at] = key.split('!');
    const found = index.at({ sheet: sheet!, ...parseCellRef(at!)! });
    if (found === undefined) throw Error(key);
    return found;
  }
  function address(id: number) {
    const ref = index.formula(id).ref;
    return ref.sheet + '!' + formatCellRef(ref);
  }
  function steps(request: OrderRequest = {}, meter = new GraphBudget()) {
    const order = finish(schedule({ index, dirty }, request, meter));
    const seen = new Set<number>();
    for (const step of order.steps) {
      for (const member of step.members) {
        expect(seen.has(member)).toBe(false);
        seen.add(member);
      }
    }
    expect(order.required).toEqual(seen);
    return order.steps.map(({ kind, members }) => {
      if (kind === 'cycle') return members.map(address);
      expect(members).toHaveLength(1);
      return address(members[0]!);
    });
  }
  const plan = (request: OrderRequest) =>
    finish(schedule({ index, dirty }, request, new GraphBudget()));
  return { source, index, dirty, id, steps, plan };
}

describe('connected formula order', () => {
  test('an input can precede one formula, many readers and one self reference', () => {
    const g = graph([
      {
        name: 'Hours',
        cells: {
          A1: 6,
          A2: 4,
          B1: { f: 'A1*2' },
          B2: { f: 'A2*2' },
          C1: { f: 'B1+B1' },
          C2: { f: 'B1+B2' },
          D1: { f: 'C1+D1' },
        },
      },
    ]);
    const self = ['Hours!D1'];
    const first = ['Hours!B1', 'Hours!C1', self];
    const all = [...first, 'Hours!B2', 'Hours!C2'];
    expect(g.steps()).toEqual(all);
    expect(g.steps({ targets: [g.id('Hours!D1')] })).toEqual(first);
    expect(g.steps({ targets: [g.id('Hours!C2')] })).toEqual(['Hours!B1', 'Hours!B2', 'Hours!C2']);
    expect(g.steps({ full: true })).toEqual(all);
  });

  test('an empty graph and an empty scope do no work', () => {
    const empty = graph([{ name: 'S', cells: { A1: 2 } }]);
    expect(empty.steps()).toEqual([]);
    expect(empty.steps({ full: true })).toEqual([]);
    const g = graph([{ name: 'S', cells: { A1: { f: 'NOW()' } } }]);
    expect(g.steps({ targets: [] })).toEqual([]);
    expect(g.dirty.size).toBe(1);
    g.dirty.clear();
    expect(g.steps({ targets: [], verified: () => true }, new GraphBudget({ visits: 0 }))).toEqual(
      []
    );
  });

  test('driver, self read, separate cycles and blocked readers stay distinct', () => {
    const g = graph([
      {
        name: 'Zed',
        cells: {
          A1: { f: 'B1+Alpha!A1' },
          B1: { f: 'Alpha!A1+Alpha!A1' },
          C1: { f: 'Alpha!C1+B1' },
          D1: { f: 'SUM(D:D)+E1' },
          E1: { f: '6*7' },
        },
      },
      {
        name: 'Alpha',
        cells: {
          A1: { f: 'Zed!B1+Zed!D1' },
          B1: { f: 'C1+Zed!C1' },
          C1: { f: 'Zed!C1+Zed!B1' },
        },
      },
    ]);
    const first = ['Zed!E1', ['Zed!D1'], ['Zed!B1', 'Alpha!A1']];
    expect(g.steps()).toEqual([...first, 'Zed!A1', ['Zed!C1', 'Alpha!C1'], 'Alpha!B1']);
    expect(g.steps({ targets: [g.id('Zed!A1')] })).toEqual([...first, 'Zed!A1']);
    expect(g.steps({ targets: [g.id('Zed!E1')] })).toEqual(['Zed!E1']);
  });

  test('overlapping ranges, a diamond and cross edges to finished nodes form no cycle', () => {
    const g = graph([
      {
        name: 'S',
        cells: {
          A1: { f: 'B1+C1' },
          B1: { f: 'D1+D1' },
          C1: { f: 'B1+D1' },
          D1: { f: '1' },
          E1: { f: 'SUM(A1:D1,B1:C1)' },
        },
      },
    ]);
    const meter = new GraphBudget();
    expect(g.steps({}, meter)).toEqual(['S!D1', 'S!B1', 'S!C1', 'S!A1', 'S!E1']);
    expect(meter.references).toBe(9);
    expect(() => g.steps({}, new GraphBudget({ references: 8 }))).toThrow('references');
  });

  test('ties use worksheet order and coordinates after removal and replacement', () => {
    const g = graph([
      { name: 'Zed', cells: { C1: { f: '1' }, A2: { f: '2' }, B2: { f: '3' } } },
      { name: 'Alpha', cells: { A1: { f: 'Zed!C1+Zed!A2' } } },
    ]);
    const order = ['Zed!C1', 'Zed!A2', 'Zed!B2', 'Alpha!A1'];
    const targets = order.map(g.id).reverse();
    expect(g.steps({ targets })).toEqual(order);
    const old = g.id('Zed!C1');
    const place = g.index.formula(old).ref;
    const edit = g.index.editor({ source: g.source }, new GraphBudget());
    edit(place, null);
    g.dirty.delete(old);
    expect(() => g.steps({ targets: [old], verified: () => true })).toThrow('invalid-source');
    const current = edit(place, { ...place, available: true })!;
    expect(current).not.toBe(old);
    g.dirty.add(current);
    expect(g.steps()).toEqual(order);
    expect(g.steps({ full: true })).toEqual(order);
  });

  test('the order skips only clean verified prerequisites', () => {
    const stored = { kind: 'number', value: 87 } as const;
    const g = graph([
      { name: 'Input', cells: { A1: { f: '2*3', stored }, B1: { f: 'FOO(1)', stored } } },
      { name: 'Out', cells: { A1: { f: 'Input!A1+1' }, B1: { f: 'Input!B1+1' } } },
    ]);
    const a = g.id('Input!A1');
    const target = g.id('Out!A1');
    const targets = [target, target];
    const verified = (n: number) => n === a;
    expect(g.steps({ targets, verified })).toEqual(['Input!A1', 'Out!A1']);
    g.dirty.delete(a);
    expect(g.steps({ targets })).toEqual(['Input!A1', 'Out!A1']);
    expect(g.steps({ targets, verified })).toEqual(['Out!A1']);
    g.dirty.delete(target);
    expect(g.steps({ targets, verified: () => true })).toEqual([]);
    expect(g.steps({ verified })).toEqual(['Input!B1', 'Out!B1']);
    expect(g.steps({ full: true, verified })).toEqual(['Input!A1', 'Input!B1', 'Out!A1', 'Out!B1']);
    expect(g.source.calls.cell).toBe(4);
  });

  test('unavailable formulas cannot supply proof', () => {
    const g = graph([{ name: 'Lost', available: false, cells: { A1: { f: '3' } } }]);
    g.dirty.clear();
    expect(g.steps({ targets: [g.id('Lost!A1')], verified: () => true })).toEqual(['Lost!A1']);
  });

  test('volatile readers override an old proof and keep unrelated branches outside scope', () => {
    const g = graph([
      { name: 'Clock', cells: { A1: { f: 'NOW()' }, B1: { f: 'TODAY()' }, C1: { f: '2+2' } } },
      {
        name: 'Main',
        cells: {
          A1: { f: 'Clock!A1-Clock!B1' },
          B1: { f: 'A1+Clock!C1' },
          C1: { f: 'B1+1' },
        },
      },
    ]);
    g.dirty.clear();
    const verified = () => true;
    const due = ['Clock!A1', 'Clock!B1', 'Main!A1', 'Main!B1'];
    expect(g.steps({ targets: [g.id('Main!B1')], verified })).toEqual(due);
    expect(g.steps({ verified })).toEqual([...due, 'Main!C1']);
    expect(g.dirty.size).toBe(0);
  });

  test('a retry leaves a proven cycle and its readers alone', () => {
    const g = graph([
      {
        name: 'S',
        cells: {
          A1: { f: '1+1' },
          B1: { f: 'A1+C1' },
          C1: { f: 'B1' },
          D1: { f: 'C1+1' },
          E1: { f: 'A1+D1' },
          F1: { f: 'NOW()+G1' },
          G1: { f: 'F1' },
        },
      },
    ]);
    g.dirty.clear();
    const cycles = new Set(['S!B1', 'S!C1', 'S!F1', 'S!G1'].map(g.id));
    const circular = (id: number) => cycles.has(id);
    const request = { retry: [g.id('S!A1')], verified: (id: number) => id !== g.id('S!A1') };
    // B1 reads A1, but a first value of A1 cannot end its cycle. The time can end the other one.
    expect(g.steps({ ...request, circular })).toEqual(['S!A1', 'S!E1', ['S!F1', 'S!G1']]);
    expect(g.steps(request)).toEqual(['S!A1', ['S!B1', 'S!C1'], 'S!D1', 'S!E1', ['S!F1', 'S!G1']]);
  });

  test('work limits and cancellation leave every identity pending', () => {
    const g = graph([{ name: 'S', cells: { A1: { f: '2' }, B1: { f: 'A1' }, C1: { f: '3' } } }]);
    const exact = new GraphBudget();
    const want = g.steps({}, exact);
    expect(g.steps({}, new GraphBudget({ visits: exact.visits }))).toEqual(want);
    expect(() => g.steps({}, new GraphBudget({ visits: exact.visits - 1 }))).toThrow('visits');
    expect(() => g.steps({}, new GraphBudget({ formulas: 2 }))).toThrow('formulas');
    const controller = new AbortController();
    controller.abort();
    expect(() => g.steps({}, new GraphBudget({}, controller.signal))).toThrow('cancelled');
    expect(g.dirty.size).toBe(3);
    expect(g.steps()).toEqual(want);
  });
});

// Six addresses in worksheet, row and column order. Compute transitive closure
// independently with bit sets. A ready cell can reach only its own component.
const places = ['Zed!C1', 'Zed!A2', 'Zed!B2', 'Alpha!A1', 'Alpha!B1', 'Alpha!A2'];
function independent(inputs: readonly number[]) {
  const links = [...inputs];
  for (let k = 0; k < places.length; k++)
    for (let i = 0; i < places.length; i++)
      if (links[i]! & (1 << k)) links[i] = links[i]! | links[k]!;
  let left = (1 << places.length) - 1;
  const steps: CalculationStep[] = [];
  while (left) {
    const id = places.findIndex(
      (_, i) =>
        (left & (1 << i)) !== 0 &&
        places.every((_, j) => !(left & links[i]! & (1 << j)) || (links[j]! & (1 << i)) !== 0)
    );
    if (id < 0) throw Error('Missing ready component');
    const group = links[id]! & left;
    const members = group ? places.flatMap((_, j) => (group & (1 << j) ? [j] : [])) : [id];
    steps.push({ kind: group ? 'cycle' : 'formula', members });
    left &= ~(group | (1 << id));
  }
  return steps;
}

test('200 fixed seeds each replace 100 formulas and preserve independent component order', () => {
  const sheets: MemorySheet[] = [
    { name: 'Zed', cells: { C1: { f: '1' }, A2: { f: '1' }, B2: { f: '1' } } },
    { name: 'Alpha', cells: { A1: { f: '1' }, B1: { f: '1' }, A2: { f: '1' } } },
  ];
  for (let seed = 0; seed < 200; seed++) {
    const g = graph(sheets);
    expect(places.map(g.id)).toEqual([0, 1, 2, 3, 4, 5]);
    const inputs = places.map(() => 0);
    let state = 0x9e3779b9 ^ seed;
    function next() {
      state ^= state << 13;
      state ^= state >>> 17;
      state ^= state << 5;
      return state >>> 0;
    }
    for (let turn = 0; turn < 100; turn++) {
      const meter = new GraphBudget();
      const id = next() % places.length;
      const place = g.index.formula(id).ref;
      const mask = next() & next() & 63;
      inputs[id] = mask;
      const f = places.filter((_, n) => mask & (1 << n)).join('+') || '1';
      const source = g.source.with(place.sheet, { [formatCellRef(place)]: { f } });
      g.index.editor({ source }, meter)(place, { ...place, available: true });
      const order = finish(schedule(g, {}, meter));
      expect(order.steps, 'seed ' + seed + ', turn ' + turn).toEqual(independent(inputs));
    }
  }
}, 30_000);

test('a 50,000-cell chain yields, then a late back edge makes one cycle', () => {
  const n = 50_000;
  const cells: Record<string, { f: string }> = {};
  for (let i = 1; i <= n; i++) cells['A' + i] = { f: i < n ? 'A' + (i + 1) : '1' };
  const meter = new GraphBudget();
  const g = graph([{ name: 'S', cells }], meter);
  const order = finish(schedule(g, { targets: [0] }, meter));
  expect(order.steps).toHaveLength(n);
  expect(order.steps.every((s, i) => s.kind === 'formula' && s.members[0] === n - 1 - i)).toBe(
    true
  );
  const place = g.index.formula(n - 1).ref;
  const source = g.source.with('S', { ['A' + n]: { f: 'A1' } });
  g.index.editor({ source }, new GraphBudget())(place, { ...place, available: true });
  const abort = new AbortController();
  const run = schedule(g, {}, new GraphBudget({}, abort.signal));
  expect(run.next().done).toBe(false);
  abort.abort();
  expect(() => run.next()).toThrow('cancelled');
  expect(g.dirty.size).toBe(n);
  const again = finish(schedule(g, {}, new GraphBudget()));
  expect(again.steps).toHaveLength(1);
  expect(again.steps[0]!.kind).toBe('cycle');
  expect(again.steps[0]!.members).toHaveLength(n);
  expect(again.steps[0]!.members.every((id, i) => id === i)).toBe(true);
}, 30_000);

test('50,000 readers sort once after one input. A narrow request ignores unrelated readers.', () => {
  const n = 50_000;
  const cells: Record<string, { f: string }> = { A1: { f: '1' } };
  for (let i = 1; i <= n; i++) cells['B' + i] = { f: '$A$1' };
  const meter = new GraphBudget();
  const g = graph([{ name: 'S', cells }], meter);
  const order = finish(schedule(g, {}, meter));
  expect(order.steps).toHaveLength(n + 1);
  expect(order.steps.every((s, i) => s.kind === 'formula' && s.members[0] === i)).toBe(true);
  const small = new GraphBudget({ visits: 100 });
  expect(g.steps({ targets: [n] }, small)).toEqual(['S!A1', 'S!B50000']);
  expect(g.source.calls.formulas).toBe(1);
}, 30_000);

test('100,000 sparse pairs admit a cold order. Each warm query visits one independent formula.', () => {
  const cells: Record<string, number | { f: string }> = {};
  for (let r = 1; r <= 10_000; r++) {
    cells['A' + r] = r;
    cells['B' + r] = { f: 'A' + r + '*2' };
  }
  const meter = new GraphBudget();
  const g = graph(
    Array.from({ length: 10 }, (_, n) => ({ name: 'S' + n, cells })),
    meter
  );
  const all = finish(schedule(g, {}, meter));
  expect(all.steps).toHaveLength(100_000);
  expect(all.steps.every((step, i) => step.kind === 'formula' && step.members[0] === i)).toBe(true);
  g.dirty.clear();
  const warm = new GraphBudget({ visits: 50_000 });
  for (let turn = 0; turn < 1_000; turn++) {
    const sheet = 'S' + (turn % 10);
    const row = (turn * 7919) % 10_000;
    g.index.readers({ sheet, row, col: 0 }, warm, (id) => g.dirty.add(id));
    const order = finish(schedule(g, {}, warm));
    const expected = (turn % 10) * 10_000 + row;
    expect(order.steps).toEqual([{ kind: 'formula', members: [expected] }]);
    g.dirty.clear();
  }
  expect(g.source.calls.formulas).toBe(1);
}, 30_000);

test('a retried formula lasts when no volatile formula is a known input', () => {
  // D1 reads a volatile formula, B1 is one, and E1 has only a possible read of one.
  const g = graph([
    {
      name: 'S',
      cells: {
        A1: { f: '1+1' },
        B1: { f: 'NOW()' },
        C1: { f: 'A1+1' },
        D1: { f: 'B1+1' },
        E1: { f: 'SUM(A1:B1)' },
      },
    },
  ]);
  const area = (left: number, right: number) => [{ top: 0, left, bottom: 0, right }];
  const reads = [
    { sheet: 'S', areas: area(0, 0), start: 0 },
    { sheet: 'S', areas: area(0, 1), start: 0, possible: true as const },
  ];
  finish(g.index.replaceReads(new Map([[g.id('S!E1'), reads]]), new GraphBudget()));
  g.dirty.clear();
  const lasting = (...keys: string[]) => {
    const retry = keys.map(g.id);
    const set = g.plan({ retry, verified: (id) => !retry.includes(id) }).lasting;
    return keys.filter((key) => set.has(g.id(key)));
  };
  expect(lasting('S!B1', 'S!C1', 'S!D1', 'S!E1')).toEqual(['S!C1', 'S!E1']);
  expect(lasting('S!B1', 'S!D1')).toEqual([]);
  const at = { sheet: 'S', row: 0, col: 1 };
  const follows = (key: string) => g.index.follows(g.id(key), at, new GraphBudget());
  expect(['S!D1', 'S!E1'].map(follows)).toEqual([true, false]);
});

test('plan independent amounts in sheet order even after a reverse request', () => {
  const addresses = Array.from({ length: 512 }, (_, i) => 'B' + (i + 1));
  const g = graph([
    { name: 'Ledger', cells: Object.fromEntries(addresses.map((at) => [at, { f: '2*3' }])) },
  ]);
  const order = addresses.map((at) => 'Ledger!' + at);
  const budget = new GraphBudget();
  expect(g.steps({ full: true }, budget)).toEqual(order);
  expect(budget.visits).toBeLessThan(512 * 12);
  expect(g.steps({ targets: order.map(g.id).reverse() })).toEqual(order);
});
