/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the extra beta family: evaluate formula text at S!H2 over a memory sheet, with
// the family as the connected function table of the evaluator (`EvalContext.functions`).
//
// The sheet has probe cells: Z2 is TRUE, Z3 is the text "2", Z4 is the text "x", Z5 is #N/A, and
// A1 is 0.5. Expected numbers are literals in each test, from closed forms that do not use the
// code under test. A number compares by a tolerance that the test states.
import { expect } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

export const PROBES: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  A1: 0.5,
};

/** The value of formula text at S!H2 as text, with the steps that the run counted. */
export function run(text: string, limits?: Partial<EngineLimits>) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 1, col: 7 };
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: entries(),
  });
  return { value: show(result), steps: counter.steps };
}

/** The value of formula text as text. */
export const value = (text: string) => run(text).value;

/** The value of formula text is a number within `relative` of `expected` (or exact for 0). */
export function near(text: string, expected: number, relative: number): void {
  const got = value(text);
  const n = Number(got);
  if (!Number.isFinite(n) || got.trim() === '') throw new Error(`${text} gave ${got}`);
  const scale = Math.abs(expected) || 1;
  expect(Math.abs(n - expected) / scale).toBeLessThanOrEqual(relative);
}
