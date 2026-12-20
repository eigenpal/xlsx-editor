/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The work that a source does before it gives a cell (`CellSource.pendingCodeUnits`): the build
// charges it to `build-code-units` before the read, and a run charges it as steps before a cell
// or range read. A source with no such work keeps the counts of before.
import { describe, expect, test } from 'bun:test';
import { buildFormulaGraph } from '../graph';
import { runFormulas } from '../run';
import type { CellSource } from '../source';
import { memorySource } from './memory-source';

const withPending = (source: CellSource, units: Map<string, number>): CellSource => ({
  ...source,
  pendingCodeUnits: (sheet, row, col) => units.get(`${sheet}!${row}:${col}`) ?? 0,
});

describe('pending source work', () => {
  test('a build charges it before the read, whatever the read gives', () => {
    const plain = memorySource([{ name: 'S', cells: { A1: { f: '1+1' } } }]);
    const control = buildFormulaGraph(plain, { maxBuildCodeUnits: 3 });
    expect(control.status).toBe('done');
    const source = withPending(plain, new Map([['S!0:0', 100]]));
    expect(buildFormulaGraph(source, { maxBuildCodeUnits: 102 })).toMatchObject({
      status: 'limit',
      cap: 'build-code-units',
    });
    const done = buildFormulaGraph(source, { maxBuildCodeUnits: 103 });
    expect(done.status === 'done' && done.work['build-code-units']).toBe(103);
  });

  test('a run charges it as steps before a cell read and a range position', () => {
    const steps = (source: CellSource) => {
      const r = runFormulas(source, source.formulas());
      if (r.status !== 'done') throw new Error(r.cap);
      return r.work['run-steps'];
    };
    for (const f of ['B1+1', 'SUM(B1:B2)']) {
      const plain = memorySource([{ name: 'S', cells: { A1: { f }, B1: 5, B2: 6 } }]);
      const pending = withPending(plain, new Map([['S!0:1', 1000]]));
      expect(steps(pending) - steps(plain)).toBe(1000);
    }
  });
});
