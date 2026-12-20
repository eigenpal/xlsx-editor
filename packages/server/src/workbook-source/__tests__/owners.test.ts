/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The owners of cells that a user does not write (server task 2.2): the output of a pivot table
// (`x:location/@ref`, `CT_Location`, ECMA-376 Part 1, 18.10.1.49) and of an array formula or data
// table (`x:f/@ref`, `ST_Ref`, 18.18.62). A run never reads or calculates report output, a proof
// never names it, a read shows its stale state, and each owner check costs the ranges near the
// cell, not every range of the sheet.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  SALES,
  buildPivotWorkbook,
  salesOutput,
} from '../../../../../scripts/fixtures/pivot-report-cases.ts';
import { runFormulas } from '../../formula-engine/run';
import type { CellRef } from '../../formula-engine/source';
import { MAX_SHEET_BOXES } from '../box-index';
import { proofLayer, provenCellSource } from '../proven-source';
import { readStoredPage, type ReadCell } from '../read-pages';
import type { WorkbookSnapshot } from '../snapshot';
import { capture, open } from './fixtures';

const H1: CellRef = { sheet: 'Data', row: 0, col: 7 };

function proven(snapshot: WorkbookSnapshot) {
  const made = provenCellSource(snapshot, null);
  if (!made.ok) throw new Error(made.refusal);
  return made;
}

function cellAt(snapshot: WorkbookSnapshot, sheet: number, row: number, col: number): ReadCell {
  const r = readStoredPage(snapshot, null, {
    revision: snapshot.revision,
    generation: 0,
    sheet,
    r0: row,
    c0: col,
    r1: row,
    c1: col,
  });
  if (!r.ok) throw new Error(r.refusal);
  return r.page.cells[0]!;
}

/** The worked report, with `Report!B5` holding the formula `10+35` and cache 45. */
function formulaReport(formula: string) {
  const output = new Map(salesOutput());
  output.set(5, ['<c r="B5"><f>10+35</f><v>45</v></c>']);
  const opened = open(buildPivotWorkbook({ reports: [{ ...SALES, output }] }));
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

describe('a formula inside report output', () => {
  test('a full run neither calculates it nor reads it', () => {
    const snapshot = formulaReport('Report!B5+1');
    const { source, work } = proven(snapshot);
    expect([...source.formulas()].some((f) => f.sheet === 'Report')).toBe(false);
    expect(work().blockedFormulas).toBe(1);
    const r = runFormulas(source, source.formulas());
    if (r.status !== 'done') throw new Error(r.cap);
    expect(r.results.get('Report')).toBeUndefined();
    expect(r.results.get('Data')!.get('H1')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'Report!B5',
    });
  });

  test('a targeted run, a direct read, and a range read give unknown', () => {
    const snapshot = formulaReport('SUM(Report!B5:B5)+1');
    const { source } = proven(snapshot);
    expect(source.cell('Report', 4, 1)).toEqual({ kind: 'unknown' });
    const range = [...source.cells('Report', { top: 4, left: 1, bottom: 4, right: 1 })];
    expect(range.map((p) => p.input)).toEqual([{ kind: 'unknown' }]);
    const r = runFormulas(source, [H1]);
    expect(r.status === 'done' && r.results.get('Data')!.get('H1')).toEqual({
      kind: 'unsupported',
      reason: 'unknown-input',
      subject: 'Report!B5',
    });
  });

  test('a proof cannot name it', () => {
    const snapshot = formulaReport('Report!B5+1');
    const value = { kind: 'number', value: 75 } as const;
    expect(proofLayer(snapshot, 1, [{ sheet: 'Report', row: 4, col: 1, value }])).toEqual({
      ok: false,
      refusal: 'report-output',
    });
  });
});

describe('the stale state of report output on a read', () => {
  const edit = (cache?: { invalid: boolean }) => {
    const opened = open(buildPivotWorkbook(cache ? { cache } : {}));
    const ops = [
      {
        op: 'setCellValue' as const,
        sheet: 'Data',
        ref: 'C2',
        value: { type: 'number' as const, value: 25 },
      },
    ];
    expect(opened.store.transact(ops).ok).toBe(true);
    return { before: opened.snapshot, after: capture(opened.store) };
  };

  test('a source edit marks the stored output stale, with a valid or an invalid cache', () => {
    for (const cache of [undefined, { invalid: true }]) {
      const { after } = edit(cache);
      expect(cellAt(after, 1, 4, 1)).toMatchObject({
        value: { kind: 'number', value: 10 },
        origin: 'stored',
        stale: true,
        derived: 'report',
      });
    }
  });

  test('stored output of an unedited, valid report is not stale', () => {
    const { before } = edit();
    expect(cellAt(before, 1, 4, 1)).toMatchObject({ stale: false, derived: 'report' });
  });
});

describe('array output', () => {
  const book = (calcPr: string) =>
    open(
      buildXlsx({
        calcPr,
        sheets: [
          {
            name: 'Calc',
            rows: row(1, ['<c r="A1"><f t="array" ref="A1:B1">{2,4}</f><v>2</v></c>', c('B1', 4)]),
          },
        ],
      })
    ).snapshot;

  test('a flag marks each cell of the range stale, not only the master', () => {
    const s = book('calcId="1" fullCalcOnLoad="1"');
    expect(cellAt(s, 0, 0, 0)).toMatchObject({ formula: true, stale: true, derived: null });
    expect(cellAt(s, 0, 0, 1)).toMatchObject({ formula: false, stale: true, derived: 'array' });
  });

  test('without a flag, the stored output is shown as stored', () => {
    expect(cellAt(book('calcId="1"'), 0, 0, 1)).toMatchObject({ stale: false });
  });
});

describe('the work of owner checks', () => {
  /** Report-range visits to find the first unknown position of one range read. */
  function reportVisits(n: number) {
    const reports = Array.from({ length: n }, (_, i) => ({
      ...SALES,
      name: `Pivot${i}`,
      ref: `A${i * 6 + 1}:D${i * 6 + 5}`,
      output: new Map(),
    }));
    const { snapshot } = open(buildPivotWorkbook({ reports }));
    const { source } = proven(snapshot);
    const first = source.cells('Report', { top: 0, bottom: n * 6 - 1, left: 0, right: 3 });
    expect([...first][0]).toMatchObject({ row: 0, col: 0, input: { kind: 'unknown' } });
    expect(snapshot.work().reportScans).toBe(1);
    return snapshot.work().reportVisits;
  }

  test('report visits grow with the reports near the area, not with their square', () => {
    const small = reportVisits(8);
    const large = reportVisits(64);
    // A check of every report for every report would be 64 times as much work.
    expect(large / small).toBeLessThan(16);
    expect(large).toBeLessThanOrEqual(64 * 32);
  });

  /** Block visits of a full run over `n` array masters, one on each row. */
  function blockRun(n: number) {
    const rows = Array.from({ length: n }, (_, i) =>
      row(i + 1, [
        `<c r="A${i + 1}"><f t="array" ref="A${i + 1}:B${i + 1}">{1,2}</f><v>1</v></c>`,
        c(`B${i + 1}`, 2),
      ])
    ).join('');
    const { snapshot } = open(buildXlsx({ sheets: [{ name: 'S', rows }] }));
    const { source } = proven(snapshot);
    const r = runFormulas(source, source.formulas());
    return { r, visits: snapshot.work().blockVisits };
  }

  test('block visits grow with the masters, not with their square', () => {
    const small = blockRun(32);
    const large = blockRun(128);
    expect(large.r.status).toBe('done');
    // A check of every master for every master would be 16 times as much work.
    expect(large.visits / small.visits).toBeLessThan(6);
    expect(large.visits).toBeLessThanOrEqual(128 * 16);
  });

  test('a sheet with more ranges than an index takes is unavailable, not scanned', () => {
    const { r } = blockRun(MAX_SHEET_BOXES + 1);
    if (r.status !== 'done') throw new Error(r.cap);
    expect(r.results.get('S')!.get('A1')).toEqual({
      kind: 'unsupported',
      reason: 'outside-subset',
      subject: 'unreached-sheet',
    });
  });
});
