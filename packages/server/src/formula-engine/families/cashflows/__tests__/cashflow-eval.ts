/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the cash flow family: evaluate formula text at one cell of a memory source
// through `evaluateTree`, with the family as the connected functions of the evaluation. The
// shared function table is not changed. A formula cell input reads its stored value, or
// `input-not-calculated` without one.
import { unsupported, type FormulaResult } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

/**
 * The probe cells of the committed cases: Z1 has no cell, Z2 is TRUE, Z3 the text "2", Z4 the
 * text "x", Z5 #N/A, Y1:Y3 the numbers 1 to 3, A1:A5 and A8:E8 the odd numbers 1 to 9, and B1:B5
 * texts. The formula is at H2, so Y1:Y3 intersects at Y2.
 */
export const GRID: Record<string, MemoryCell> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B1: 'a',
  B2: 'b',
  B3: 'a',
  B4: 'b',
  B5: 'c',
  A8: 1,
  B8: 3,
  C8: 5,
  D8: 7,
  E8: 9,
};

export interface CashflowRun {
  /** The result as `show` writes it, with the gap of an open call after it. */
  readonly text: string;
  readonly result: FormulaResult | { status: 'limit' };
  readonly steps: number;
  /** The gaps of the open calls, as "NAME gap". */
  readonly gaps: readonly string[];
}

/** The connected functions of a test: the cash flow family, with its gaps collected. */
export function testFunctions(gaps: string[] = []): ReadonlyMap<string, FunctionEntry> {
  return entries({ onOpen: (name, gap) => void gaps.push(`${name} ${gap}`) });
}

/** Evaluate `text` at `at` (S!H2 by default) over the cells of sheet S (`GRID` by default). */
export function evalCf(
  text: string,
  cells: Record<string, MemoryCell> = GRID,
  options: {
    readonly limits?: Partial<EngineLimits>;
    readonly at?: { row: number; col: number };
  } = {}
): CashflowRun {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = options.at ?? { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const gaps: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, cell, subject) => cell.stored ?? unsupported('input-not-calculated', subject),
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: testFunctions(gaps),
  });
  const shown = show(result);
  return {
    text: gaps.length > 0 ? `${shown} (${gaps.join(', ')})` : shown,
    result,
    steps: counter.steps,
    gaps,
  };
}

/** The result text of `text` over `GRID`. */
export const cf = (text: string, cells?: Record<string, MemoryCell>) => evalCf(text, cells).text;

/** The number of a result, or NaN when it is no number. */
export function numberOf(run: CashflowRun): number {
  const r = run.result;
  return 'kind' in r && r.kind === 'number' ? r.value : Number.NaN;
}

/** The number of `text` over `GRID`, or NaN. */
export const num = (text: string, cells?: Record<string, MemoryCell>) =>
  numberOf(evalCf(text, cells));
