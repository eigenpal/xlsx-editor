/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the AGGREGATE family: evaluate formula text at S!H2 over a memory source of the
// sheets S and T, with the family as the connected functions of the evaluation, and a profile of
// fixed facts that records each call of its callbacks.
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries, type AggregateOptions, type AggregateProfile } from '../index';

/**
 * The grid of sheet S: A1:A5 = 1, 3, 5, 7, 9; B1:B5 = a, b, TRUE, c, d; C1:C4 = 1, #N/A, 2,
 * #DIV/0!; the probes Y1:Y3 = 1, 2, 3, Z2 = TRUE, Z3 = "2", Z4 = "x", Z5 = #N/A, Z6 = 2; Z1 holds
 * no cell. Sheet T: A1:A3 = 10, 20, 30.
 */
export const GRID: Record<string, MemoryCell> = {
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B1: 'a',
  B2: 'b',
  B3: true,
  B4: 'c',
  B5: 'd',
  C1: 1,
  C2: { error: '#N/A' },
  C3: 2,
  C4: { error: '#DIV/0!' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Z6: 2,
};
export const SHEET_T: Record<string, MemoryCell> = { A1: 10, A2: 20, A3: 30 };

/** The fixed facts of a profile: rows by sheet (1-based), total cells as `Sheet!A1`. */
export interface Facts {
  readonly hidden?: Readonly<Record<string, readonly number[]>>;
  readonly filtered?: Readonly<Record<string, readonly number[]>>;
  readonly totals?: Readonly<Record<string, 'subtotal' | 'aggregate'>>;
  readonly filteredRows?: AggregateProfile['filteredRows'];
}

/** The calls of the callbacks of one profile. */
export interface Calls {
  rows: string[];
  totals: string[];
}

const colName = (col: number) => String.fromCharCode(65 + col);

/** A profile of fixed facts, with the record of its calls. */
export function profileOf(facts: Facts = {}): { profile: AggregateProfile; calls: Calls } {
  const calls: Calls = { rows: [], totals: [] };
  const profile: AggregateProfile = {
    rowState: (sheet, row) => {
      calls.rows.push(`${sheet}!${row + 1}`);
      if (facts.filtered?.[sheet]?.includes(row + 1)) return 'filtered';
      return facts.hidden?.[sheet]?.includes(row + 1) ? 'hidden' : 'visible';
    },
    totalCall: (sheet, row, col) => {
      const ref = `${sheet}!${colName(col)}${row + 1}`;
      calls.totals.push(ref);
      return facts.totals?.[ref] ?? 'none';
    },
    ...(facts.filteredRows ? { filteredRows: facts.filteredRows } : {}),
  };
  return { profile, calls };
}

export interface EvalOptions extends AggregateOptions {
  readonly limits?: Partial<EngineLimits>;
}

/** The value of `text` as text, with the steps that it counted. */
export function run(text: string, options: EvalOptions = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = { row: 1, col: 7 };
  const source = memorySource([
    { name: 'S', cells: GRID },
    { name: 'T', cells: SHEET_T },
  ]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const references = rangeReader({ source, sheet: 'S', ...at, counter, name: names.resolve });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references,
    functions: entries(options),
  });
  return { value: show(result), steps: counter.steps };
}

/** The value of `text` with the profile of `facts`. */
export const value = (text: string, facts: Facts = {}) =>
  run(text, { profile: profileOf(facts).profile }).value;
