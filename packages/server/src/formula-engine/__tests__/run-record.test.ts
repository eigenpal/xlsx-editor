/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The test of a full run against the measured record (design D7, workbook-formulas task 5.2):
// each formula cell of the calculation fixture, with the `now` of the record, gives the current
// expectation of its case (`calc-cases.ts`).
import { describe, expect, test } from 'bun:test';
import { readFileSync } from 'node:fs';
import { join } from 'node:path';
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import {
  CALC_CASES,
  currentExpect,
  designValue,
} from '../../../../../scripts/fixtures/calc-cases.ts';
import { CALC_FIXTURE_PATH } from '../../../../../scripts/fixtures/calc-catalog.ts';
import {
  calculatedCell,
  calculatedRecord,
  type CalculatedCell,
} from '../../../../../scripts/fixtures/calculated.ts';
import { numberText, type FormulaResult } from '../../formula/formula-values';
import { runFormulas } from '../run';
import { packageSource } from './package-source';

/** A result as the record writes a cell, or the reason and its subject. */
function asCell(result: FormulaResult): CalculatedCell | string {
  switch (result.kind) {
    case 'number':
      return { t: 'n', v: numberText(result.value) };
    case 'string':
      return { t: 'str', v: result.text };
    case 'boolean':
      return { t: 'b', v: result.value ? '1' : '0' };
    case 'error':
      return { t: 'e', v: result.code };
    case 'unsupported':
      return `${result.reason}${result.subject ? ` ${result.subject}` : ''}`;
  }
}

/** The same type, text, and double as a cell of the record. */
function same(result: FormulaResult, cell: CalculatedCell): boolean {
  const mine = asCell(result);
  if (typeof mine === 'string' || mine.t !== cell.t) return false;
  return cell.t === 'n' ? Number(mine.v) === Number(cell.v) : mine.v === cell.v;
}

describe('a full run against the measured record (design D7)', () => {
  const record = calculatedRecord();
  const fixture = packageSource(
    readFileSync(join(import.meta.dir, '../../../../..', CALC_FIXTURE_PATH))
  );
  const run = runFormulas(fixture, fixture.formulas(), { now: record.now });

  test('a full run gives a result for each formula cell of the fixture, and each has a case', () => {
    if (run.status !== 'done') throw new Error(run.cap);
    const keys: string[] = [];
    for (const [sheet, cells] of run.results)
      for (const ref of cells.keys()) keys.push(`${sheet}!${ref}`);
    const formulas = [...fixture.formulas()].map((f) => `${f.sheet}!${formatCellRef(f)}`);
    expect(keys).toEqual(formulas);
    expect(keys.filter((key) => !CALC_CASES.has(key))).toEqual([]);
    expect(keys.length).toBe(CALC_CASES.size);
  });

  test('each formula cell gives the current expectation of its case', () => {
    if (run.status !== 'done') throw new Error(run.cap);
    const kinds = new Map<string, number>();
    for (const [key, c] of CALC_CASES) {
      const bang = key.lastIndexOf('!');
      const sheet = key.slice(0, bang);
      const ref = key.slice(bang + 1);
      const result = run.results.get(sheet)?.get(ref);
      if (!result) throw new Error(`${key}: no result`);
      const measured = calculatedCell(record, sheet, ref);
      const expectation = currentExpect(c);
      kinds.set(expectation.kind, (kinds.get(expectation.kind) ?? 0) + 1);
      switch (expectation.kind) {
        case 'record':
          expect([key, asCell(result)]).toEqual([
            key,
            same(result, measured) ? asCell(result) : measured,
          ]);
          break;
        case 'unsupported':
          expect([key, asCell(result)]).toEqual([
            key,
            `${expectation.reason}${expectation.subject ? ` ${expectation.subject}` : ''}`,
          ]);
          break;
        case 'measured-difference':
          expect([key, same(result, designValue(expectation.design, record.now))]).toEqual([
            key,
            true,
          ]);
          expect([key, same(result, measured)]).toEqual([key, false]);
          break;
        case 'double-arithmetic':
          // A double result that the record holds rounded: a calculated value, not the record.
          expect([key, typeof asCell(result) === 'object', same(result, measured)]).toEqual([
            key,
            true,
            false,
          ]);
          break;
        case 'pending':
          // A case whose task has not landed: an unsupported result, never a value.
          expect([key, result.kind]).toEqual([key, 'unsupported']);
          break;
      }
    }
    // Each kind of expectation occurs. With tasks 6.1 to 6.5 complete, no case is pending.
    expect([...kinds.keys()].sort()).toEqual([
      'double-arithmetic',
      'measured-difference',
      'record',
      'unsupported',
    ]);
  });
});
