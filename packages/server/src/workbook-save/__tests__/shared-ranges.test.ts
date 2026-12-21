/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The server sheet reader, the cached results write of core, and the independent reopen check
// read the master range of a shared group (`@ref`, `ST_Ref`, ECMA-376 Part 1, 18.18.62) as one
// A1 reference (18.17.2.3.1): `$` markers, letters in either case, leading zeros in a row, whole
// columns or rows, and ends in either order. A range that one reads and another does not would
// leave a supplied result that the save cannot write. A spelling that names no range, or two
// master ranges that overlap (`CT_CellFormula`, 18.3.1.40), makes the sheet unavailable before
// a result is published, and the reopen check names it. Each workbook is a small synthetic
// fixture; each result is supplied by the test.
import { describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import {
  calculate,
  edit,
  ledgerOf,
  writerOf,
} from '../../workbook-results/__tests__/results-fixtures';
import type { SuppliedResult } from '../../workbook-results/types';
import { snapshotCellSource } from '../../workbook-source/sheet-reader';
import { saveWorkbookCopy } from '../save-copy';
import { inspect, refRange } from './reopen-inspect.test';

const result = (row: number, col: number, formula: string, value: number): SuppliedResult => ({
  sheet: 'Inputs',
  row,
  col,
  formula,
  result: { kind: 'number', value },
});

/** Edits A1, reads the sheet, supplies a result for each formula the reader gives, and saves. */
function run(bytes: Uint8Array, supply: (row: number, col: number) => SuppliedResult) {
  const w = writerOf(bytes);
  const ledger = ledgerOf(w);
  edit(w, 'A1', { type: 'number', value: 3 });
  expect(ledger.observe(w.view()!).ok).toBe(true);
  const snapshot = w.view()!.snapshot;
  if (snapshot === null) throw new Error('no snapshot');
  const source = snapshotCellSource(snapshot)!;
  // The fixture has one sheet: every available formula is on Inputs.
  const formulas = Array.from(source.formulas()).filter((f) => f.available);
  calculate(
    ledger,
    formulas.map((f) => supply(f.row, f.col))
  );
  const saved = saveWorkbookCopy(w, ledger, { kind: 'plain', unattended: false });
  return { formulas: formulas.length, saved };
}

/** Group 7 at B1 over `ref`, with children B2:B`n` that spell the group as `si`. */
function column(ref: string, si: string, n: number): Uint8Array {
  const rows = Array.from({ length: n }, (_, i) =>
    row(i + 1, [
      c(`A${i + 1}`, 2),
      i === 0
        ? `<c r="B1"><f t="shared" si="7" ref="${ref}">A1*2</f><v>0</v></c>`
        : `<c r="B${i + 1}"><f t="shared" si="${si}"/><v>0</v></c>`,
    ])
  ).join('');
  return buildXlsx({ sheets: [{ name: 'Inputs', rows }] });
}
const doubled = (row: number, col: number) => result(row, col, `A${row + 1}*2`, row === 0 ? 6 : 4);

describe('one reading of a master range', () => {
  test.each(['$B$1:$B$17', 'B1:B17', 'b1:b17', 'B01:B017', 'B17:B1', 'B:B', '$1:$17'])(
    '%s: 17 cells are read, written and reopened, with either group spelling',
    (ref) => {
      for (const si of ['7', '+007']) {
        const { formulas, saved } = run(column(ref, si, 17), doubled);
        expect(formulas).toBe(17);
        if (!saved.ok) throw new Error(`${ref} ${si}: ${JSON.stringify(saved)}`);
        expect([saved.written, saved.incomplete, saved.refused]).toEqual([17, false, []]);
        const reopened = inspect(saved.bytes);
        expect(reopened.problems).toEqual([]);
        expect(reopened.cells.get('Inputs!B1')).toMatchObject({ v: '6', ref });
        expect(reopened.cells.get('Inputs!B17')).toMatchObject({ v: '4', ft: 'shared', si });
      }
    }
  );

  test.each([
    ['B1:B3:B4', 'invalid range B1:B3:B4'],
    ['B2', 'master outside B2'],
    ['B0:B2', 'invalid range B0:B2'],
    ['B:2', 'invalid range B:2'],
    [' B1:B2', 'invalid range  B1:B2'],
  ])('%s: no formula is published and the reopen check names it', (ref, problem) => {
    const bytes = column(ref, '7', 2);
    const { formulas, saved } = run(bytes, doubled);
    expect(formulas).toBe(0);
    expect(saved.ok && saved.written).toBe(0);
    expect(inspect(bytes).problems).toContain(`Inputs!B1: ${problem}`);
  });
});

describe('master ranges that overlap (18.3.1.40)', () => {
  function two(seven: string, si: string): Uint8Array {
    const rows =
      row(1, [
        c('A1', 2),
        `<c r="B1"><f t="shared" si="7" ref="${seven}">A1*2</f><v>0</v></c>`,
        '<c r="C1"><f t="shared" si="8" ref="C1:C2">A1*3</f><v>0</v></c>',
      ]) +
      row(2, [
        c('A2', 4),
        `<c r="B2"><f t="shared" si="${si}"/><v>0</v></c>`,
        '<c r="C2"><f t="shared" si="8"/><v>0</v></c>',
      ]);
    return buildXlsx({ sheets: [{ name: 'Inputs', rows }] });
  }
  const supply = (row: number, col: number) =>
    result(row, col, `A${row + 1}*${col + 1}`, (row === 0 ? 3 : 4) * (col + 1));

  test('ranges side by side are read and written', () => {
    for (const si of ['7', '+007']) {
      const { formulas, saved } = run(two('B1:B2', si), supply);
      expect(formulas).toBe(4);
      expect(saved.ok && [saved.written, saved.incomplete]).toEqual([4, false]);
      expect(saved.ok && inspect(saved.bytes).problems).toEqual([]);
    }
  });

  test.each(['B1:C2', '$B$1:$C$2', 'B:C', '1:1'])(
    'group 7 over %s: the sheet publishes no formula, and the reopen check names the overlap',
    (seven) => {
      for (const si of ['7', '+007']) {
        const bytes = two(seven, si);
        const { formulas, saved } = run(bytes, supply);
        expect(formulas).toBe(0);
        expect(saved.ok && saved.written).toBe(0);
        expect(inspect(bytes).problems).toContain(
          `sheet Inputs: master ranges ${seven} and C1:C2 overlap`
        );
      }
    }
  );
});

describe('the A1 ranges of the independent reopen check', () => {
  test('ends in either order, whole columns and rows, and no other spelling', () => {
    expect(refRange('$b$02:A1')).toEqual({ top: 0, left: 0, bottom: 1, right: 1 });
    expect(refRange('C:$A')).toEqual({ top: 0, left: 0, bottom: 1048575, right: 2 });
    expect(refRange('$3:2')).toEqual({ top: 1, left: 0, bottom: 2, right: 16383 });
    expect(refRange('XFD1048576')).toEqual({
      top: 1048575,
      left: 16383,
      bottom: 1048575,
      right: 16383,
    });
    for (const bad of ['B', '1', 'B:1', 'B1:B', 'A0', 'XFE1', 'A1048577', 'A1:B2:C3', '$', 'B$'])
      expect([bad, refRange(bad)]).toEqual([bad, undefined]);
  });
});
