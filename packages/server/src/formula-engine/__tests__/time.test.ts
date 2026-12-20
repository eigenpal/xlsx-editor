/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The time group of design D5 (workbook-formulas task 6.5): NOW (ECMA-376 Part 1, 18.17.7.234)
// and TODAY (18.17.7.326), from the `now` of the run (design D1), and `no-clock`.
import { describe, expect, test } from 'bun:test';
import type { FormulaResult } from '../../formula/formula-values';
import { runFormulas } from '../run';
import { evalAt } from './function-eval';
import { memorySource, type MemoryCell } from './memory-source';

const at = { row: 1, col: 7 };
const timeAt = (text: string, now?: number) => evalAt(text, {}, undefined, at, now);

describe('NOW and TODAY (18.17.7.234, 18.17.7.326)', () => {
  test('NOW is the now of the run; TODAY is its day', () => {
    // The example of 18.17.7.234: 38774.95958611110 in the 1900 date system.
    expect(timeAt('NOW()', 38774.9595861111).value).toBe('38774.9595861111');
    expect(timeAt('TODAY()', 38774.9595861111).value).toBe('38774');
    expect(timeAt('TODAY()', 38773).value).toBe('38773');
    // 18.17.4.1: -4.25 is 6 pm on the day of -5.
    expect(timeAt('TODAY()', -4.25).value).toBe('-5');
    expect(timeAt('NOW()+1', 1.5).value).toBe('2.5');
  });

  test('no now, or a now that is not a finite number, is no-clock', () => {
    for (const now of [undefined, Number.NaN, Number.POSITIVE_INFINITY]) {
      expect(timeAt('NOW()', now).value).toBe('no-clock');
      expect(timeAt('TODAY()', now).value).toBe('no-clock');
    }
    expect(timeAt('IF(FALSE,NOW(),1)').value).toBe('1');
  });

  test('arguments: none', () => {
    expect(timeAt('NOW(1)', 1).value).toBe('function-not-calculated NOW');
    expect(timeAt('TODAY(,)', 1).value).toBe('function-not-calculated TODAY');
  });

  test('one step: the call; no text', () => {
    const run = timeAt('NOW()', 2);
    expect({ steps: run.steps, text: run.text }).toEqual({ steps: 1, text: 0 });
    expect(evalAt('NOW()', {}, { maxRunSteps: 1 }, at, 2).value).toBe('2');
  });
});

describe('runs (design D1, D6)', () => {
  /** Each result of a run as text. */
  function results(cells: Record<string, MemoryCell>, now?: number) {
    const source = memorySource([{ name: 'S', cells }]);
    const run = runFormulas(source, source.formulas(), now === undefined ? {} : { now });
    if (run.status !== 'done') throw new Error(run.cap);
    const out: Record<string, string> = {};
    for (const [cell, value] of run.results.get('S')!) out[cell] = show(value);
    return out;
  }
  const show = (v: FormulaResult) =>
    v.kind === 'number' ? String(v.value) : v.kind === 'unsupported' ? v.reason : v.kind;

  test('every NOW of a run is the one now; a reader of no-clock is not calculated', () => {
    const cells = {
      A1: { f: 'NOW()' },
      A2: { f: 'NOW()' },
      A3: { f: 'TODAY()' },
      B1: { f: 'A1+1' },
    };
    expect(results(cells, 46375.5)).toEqual({
      A1: '46375.5',
      A2: '46375.5',
      A3: '46375',
      B1: '46376.5',
    });
    expect(results(cells)).toEqual({
      A1: 'no-clock',
      A2: 'no-clock',
      A3: 'no-clock',
      B1: 'input-not-calculated',
    });
  });
});
