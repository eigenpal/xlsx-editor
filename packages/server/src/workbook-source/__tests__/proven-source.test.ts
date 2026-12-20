/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The calculation source of server task 2.2 (design section 3: "An imported cache alone supplies
// no proof"; spec scenario "Imported prerequisite"). The cached `x:v` of a formula cell
// (ECMA-376 Part 1, 18.3.1.96) is never a run input without a proof of the same snapshot, the
// flags of `x:calcPr` (18.2.2) never prove a value, and the output of a pivot table
// (`CT_Location`, 18.10.1.49) is unknown.
import { describe, expect, test } from 'bun:test';
import { buildPivotWorkbook } from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { runFormulas } from '../../formula-engine/run';
import type { CellRef } from '../../formula-engine/source';
import { proofLayer, provenCellSource, type ProofLayer } from '../proven-source';
import { snapshotCellSource } from '../sheet-reader';
import type { WorkbookSnapshot } from '../snapshot';
import { capture, open, quantityBook } from './fixtures';

const C1: CellRef = { sheet: 'Calc', row: 0, col: 2 };

function run(
  snapshot: WorkbookSnapshot,
  proof: ProofLayer | null,
  dirty: CellRef[],
  sheet = 'Calc'
) {
  const made = provenCellSource(snapshot, proof);
  if (!made.ok) throw new Error(made.refusal);
  const r = runFormulas(made.source, dirty);
  if (r.status !== 'done') throw new Error(r.cap);
  return { results: r.results.get(sheet)!, work: made.work() };
}

function layer(snapshot: WorkbookSnapshot, value: number, generation = 1): ProofLayer {
  const made = proofLayer(snapshot, generation, [
    { sheet: 'Calc', row: 0, col: 1, value: { kind: 'number', value } },
  ]);
  if (!made.ok) throw new Error(made.refusal);
  return made.layer;
}

describe('imported caches', () => {
  test('a reader of an unreached imported cache is unknown-input, never 1000', () => {
    const { snapshot } = open(quantityBook());
    // The control: the stored source reads the imported cache, as the isolated engine did.
    const stored = runFormulas(snapshotCellSource(snapshot)!, [C1]);
    expect(stored.status === 'done' && stored.results.get('Calc')!.get('C1')).toEqual({
      kind: 'number',
      value: 1000,
    });
    const { results, work } = run(snapshot, null, [C1]);
    expect(results.get('C1')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'B1',
    });
    // Reads, not cells: the graph build reads C1 and B1, and the run reads B1 again.
    expect(work).toMatchObject({ provenReads: 0, importedCacheDrops: 3, ownerRefusals: 0 });
  });

  test('the flags of the file never prove a value', () => {
    for (const calcPr of [
      'calcId="1" fullCalcOnLoad="0" calcCompleted="1"',
      'calcId="1" fullCalcOnLoad="1"',
    ]) {
      const { snapshot } = open(quantityBook(calcPr));
      expect(run(snapshot, null, [C1]).results.get('C1')).toMatchObject({
        reason: 'unknown-input',
      });
    }
  });

  test('a run that reaches the input calculates it and never reads its cache', () => {
    const { snapshot } = open(quantityBook());
    const { results, work } = run(snapshot, null, [{ sheet: 'Calc', row: 0, col: 0 }]);
    expect(results.get('B1')).toEqual({ kind: 'number', value: 4 });
    expect(results.get('C1')).toEqual({ kind: 'number', value: 5 });
    expect(work.provenReads).toBe(0);
  });

  test('a proof of the same snapshot is read', () => {
    const { snapshot } = open(quantityBook());
    const { results, work } = run(snapshot, layer(snapshot, 4), [C1]);
    expect(results.get('C1')).toEqual({ kind: 'number', value: 5 });
    // The build and the run read B1 from the proof; the build reads the cache of C1 and drops it.
    expect(work).toMatchObject({ provenReads: 2, importedCacheDrops: 1, ownerRefusals: 0 });
  });
});

describe('proof identity', () => {
  test('a proof of an earlier revision is refused, never read', () => {
    const { store, snapshot } = open(quantityBook());
    const old = layer(snapshot, 4);
    const ops = [
      {
        op: 'setCellValue' as const,
        sheet: 'Calc',
        ref: 'A1',
        value: { type: 'number' as const, value: 7 },
      },
    ];
    expect(store.transact(ops).ok).toBe(true);
    const next = capture(store);
    expect(provenCellSource(next, old)).toEqual({ ok: false, refusal: 'proof-snapshot' });
  });

  test('a layer with a changed revision, or one that a host builds, is refused', () => {
    const { snapshot } = open(quantityBook());
    const proof = layer(snapshot, 4);
    expect(provenCellSource(snapshot, { ...proof })).toEqual({
      ok: false,
      refusal: 'proof-snapshot',
    });
    const forged = Object.create(proof) as ProofLayer;
    expect(provenCellSource(snapshot, forged)).toEqual({ ok: false, refusal: 'proof-snapshot' });
    // A second capture of one revision is another snapshot: its proofs are its own.
    const { store, snapshot: first } = open(quantityBook());
    const again = capture(store);
    expect(again.revision).toBe(first.revision);
    expect(provenCellSource(again, layer(first, 4))).toEqual({
      ok: false,
      refusal: 'proof-snapshot',
    });
  });

  test('proof entries are checked', () => {
    const { snapshot } = open(quantityBook());
    const value = { kind: 'number', value: 1 } as const;
    const refusal = (generation: number, entries: unknown[]) => {
      const r = proofLayer(snapshot, generation, entries as never);
      return r.ok ? 'ok' : r.refusal;
    };
    expect(refusal(0, [])).toBe('bad-generation');
    expect(refusal(1.5, [])).toBe('bad-generation');
    expect(refusal(1, [{ sheet: 'Nope', row: 0, col: 0, value }])).toBe('unknown-sheet');
    expect(refusal(1, [{ sheet: 'Calc', row: -1, col: 0, value }])).toBe('bad-cell');
    expect(refusal(1, [{ sheet: 'Calc', row: 0, col: 16384, value }])).toBe('bad-cell');
    expect(refusal(1, [{ sheet: 'Calc', row: 0, col: 0, value: { kind: 'unsupported' } }])).toBe(
      'bad-value'
    );
    expect(
      refusal(1, [
        { sheet: 'Calc', row: 0, col: 1, value },
        { sheet: 'Calc', row: 0, col: 1, value },
      ])
    ).toBe('duplicate-cell');
    expect(refusal(1, [{ sheet: 'Calc', row: 0, col: 1, value }])).toBe('ok');
  });
});

describe('report output', () => {
  // `Report!A3:D7` is the output of the report `Sales` (`scripts/fixtures/pivot-report-cases.ts`).
  function reportBook(formula: string) {
    const opened = open(buildPivotWorkbook());
    const ops = [
      {
        op: 'setCellValue' as const,
        sheet: 'Data',
        ref: 'H1',
        value: { type: 'formula' as const, text: formula },
      },
    ];
    expect(opened.store.transact(ops).ok).toBe(true);
    return capture(opened.store);
  }
  const H1: CellRef = { sheet: 'Data', row: 0, col: 7 };

  test('a stored report cell is unknown to a run', () => {
    const snapshot = reportBook('Report!B5');
    const stored = snapshotCellSource(snapshot)!.cell('Report', 4, 1);
    expect(stored.kind === 'number' || stored.kind === 'string').toBe(true);
    const { results, work } = run(snapshot, null, [H1], 'Data');
    expect(results.get('H1')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'Report!B5',
    });
    expect(work.ownerRefusals).toBe(1);
    expect(snapshot.work().reportScans).toBe(1);
  });

  test('a range over the report stops at its first position, with or without a cell', () => {
    const snapshot = reportBook('SUM(Report!A1:D9)');
    const { results } = run(snapshot, null, [H1], 'Data');
    expect(results.get('H1')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'Report!A3',
    });
  });

  test('a cell outside the report reads as stored', () => {
    const snapshot = reportBook('Data!C2+0');
    const { results } = run(snapshot, null, [H1], 'Data');
    // `Data!C2` is the amount of the first source row (`WORKED_SOURCE`).
    expect(results.get('H1')).toEqual({ kind: 'number', value: 10 });
  });
});
