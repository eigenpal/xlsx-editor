/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the engineering entries: evaluate formula text at S!H2 over a memory source,
// with the engineering entries as the connected function table of the evaluation, which
// overrides the built-in table (`functions/index.ts`, `callEntry`).
import { expect } from 'bun:test';
import { unsupported, type FormulaResult } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions/table';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries, type EngineeringOptions } from '../index';

/** The inputs of one evaluation. */
export interface EvalInput {
  readonly cells?: Record<string, MemoryCell>;
  readonly limits?: Partial<EngineLimits>;
  readonly options?: EngineeringOptions;
  /** A function table in place of the engineering entries, or none for the built-in table. */
  readonly functions?: ReadonlyMap<string, FunctionEntry> | null;
}

/** The result of formula text at S!H2, as text and as a value, with its step count. */
export function run(text: string, input: EvalInput = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: input.cells ?? {} }]);
  const counter = new RunCounter(resolveEngineLimits(input.limits));
  const at = { row: 1, col: 7 };
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const functions =
    input.functions === undefined ? entries(input.options) : (input.functions ?? undefined);
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    ...(functions ? { functions } : {}),
  });
  return { value: show(result), result, steps: counter.steps, source };
}

/** The value of formula text at S!H2 as text. */
export const value = (text: string, input?: EvalInput) => run(text, input).value;

/** The value with period decimals in complex numbers (`decimalCoefficients`). */
export const lexical = (text: string, cells?: Record<string, MemoryCell>) =>
  run(text, { options: { decimalCoefficients: true }, ...(cells ? { cells } : {}) }).value;

/** The number result of formula text, or a failed assertion. */
export function numberOf(text: string, input?: EvalInput): number {
  const result: FormulaResult | { status: 'limit' } = run(text, input).result;
  if ('status' in result || result.kind !== 'number')
    throw new Error(`${text}: not a number: ${show(result)}`);
  return result.value;
}

/**
 * Assert that `actual` is within `relative` of `expected`, relative to |expected|. Each test
 * states the bound and its reason.
 */
export function expectClose(actual: number, expected: number, relative: number) {
  const error = Math.abs(actual - expected);
  const bound = relative * Math.abs(expected);
  if (!(error <= bound))
    throw new Error(`${actual} is not within ${relative} of ${expected} (error ${error})`);
  expect(error).toBeLessThanOrEqual(bound);
}

/** The cells that the cases share. Z1 is blank. */
export const SHARED: Record<string, MemoryCell> = {
  Y1: 1,
  Y2: 2,
  Y3: 3,
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
};
