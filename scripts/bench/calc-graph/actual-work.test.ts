// The formula caps use actual work, including each repeat that checks the slowdown.
import { expect, test } from 'bun:test';
import { runWork } from '../calc-graph-bench';
import { createBenchHandlers, benchRevision, type BenchOp } from './payload';
import { syntheticSource, SHEET } from './source';
import { BENCH_WORKLOADS, timedOf } from './workload-table';
import { calcWorkload, calcWorkloadAt, type CalcWorkloadKind } from './workloads';
import type { Workload, WorkloadSize } from './workload-types';

function shortened(repeat: number): Workload {
  const shape = BENCH_WORKLOADS.find((w) => w.id === 'step-graph-entries')!;
  return {
    ...shape,
    prepare(size: WorkloadSize) {
      const prepared = shape.prepare(size);
      let count = 0;
      // The same 64 answers come from one dirty cell, at a fraction of the work.
      const small = calcWorkload('step-graph-entries', 1);
      return {
        ...prepared,
        timed() {
          count++;
          return count === repeat ? timedOf(small) : prepared.timed();
        },
      };
    },
  };
}

test('the work check detects reduced work that gives the same answers', () => {
  const result = runWork([shortened(1)]);
  expect(result.pass).toBe(false);
  expect(result.workloads[0]!.work).toBe('units-mismatch');
});

for (const repeat of [1, 2, 5]) {
  test(`the worker rejects reduced work on measurement ${repeat}`, async () => {
    const handler = createBenchHandlers([shortened(repeat)]);
    const signal = new AbortController().signal;
    const run = async (op: BenchOp) =>
      handler.compute!({ revision: benchRevision({ op, size: 'tiny', index: 0 }), signal });
    await run('prepare');
    for (let i = 1; i < repeat; i++) {
      await run('measure');
      if (i === 1) await run('verify');
    }
    await expect(run('measure')).rejects.toThrow('units');
  });
}

test('the first of several repeats cannot substitute equal steps on a different graph', async () => {
  const shape = BENCH_WORKLOADS.find((w) => w.id === 'step-nodes')!;
  const prepared = shape.prepare('tiny');
  const other = calcWorkloadAt('step-range-cells', prepared.units);
  expect(other.expected).toBe(prepared.units);
  expect(other.totals.formulas).not.toBe(prepared.results);
  let count = 0;
  const handler = createBenchHandlers([
    {
      ...shape,
      prepare: () => ({
        ...prepared,
        timed: () => (++count === 2 ? timedOf(other) : prepared.timed()),
      }),
    },
  ]);
  const signal = new AbortController().signal;
  const run = async (op: BenchOp) =>
    handler.compute!({ revision: benchRevision({ op, size: 'tiny', index: 0 }), signal });
  await run('prepare');
  await run('measure');
  await run('verify');
  await expect(run('measure')).rejects.toThrow('units');
});

test('build summaries bind literal values and operator identities', () => {
  let checked = 0;
  for (const w of BENCH_WORKLOADS.filter((w) => w.unit === 'build')) {
    const p = w.prepare('tiny');
    const original = calcWorkloadAt(w.id as CalcWorkloadKind, p.size);
    const formula = (row: number) => {
      const cell = original.source.cell(SHEET, row, 0);
      if (cell.kind !== 'formula') throw new Error('shape');
      return w.id === 'formula-cells' ? '2' : cell.text.replaceAll('+', '-');
    };
    const source = syntheticSource([
      { top: 0, left: 0, cols: 1, rows: original.totals.formulas, formula },
    ]);
    const changed = timedOf({ ...original, source });
    const good = p.timed();
    if (changed.status !== 'done' || good.status !== 'done') throw new Error('limit');
    expect(changed.summarize().digest).not.toBe(good.summarize().digest);
    checked++;
  }
  expect(checked).toBe(3);
});
