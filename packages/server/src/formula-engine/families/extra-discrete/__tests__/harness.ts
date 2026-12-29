/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the extra discrete family: evaluate formula text at S!H2 with the entries of
// the family as the connected functions of the evaluation (`evaluateTree`, `functions`), over a
// memory source with a small fixed grid of cells. By default every function of the family is in
// the profile, and the discrete family is merged in, so a test can compare a call with the
// subclause function that its signature names.
import { expect } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries as discrete } from '../../discrete/index';
import { entries, FUNCTIONS, profileOf, type ExtraDiscreteProfile } from '../index';

/**
 * The grid: Z1 is empty, Z2 TRUE, Z3 the text "2", Z4 the text "x", Z5 `#N/A`; Y1:Y3 are 1, 2
 * and 3; G1 is a formula cell.
 */
export const GRID: Record<string, MemoryCell> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  G1: { f: '1+1' },
};

/** A profile with every function of the family. */
export const ALL: ExtraDiscreteProfile = profileOf(FUNCTIONS);

export interface CalcOptions {
  readonly cells?: Record<string, MemoryCell>;
  readonly limits?: Partial<EngineLimits>;
  /** The profile of the family; `ALL` when absent. */
  readonly profile?: ExtraDiscreteProfile | null;
  /** The function table; the family with the profile and the discrete family when absent. */
  readonly functions?: ReadonlyMap<string, FunctionEntry>;
}

/**
 * Evaluate formula text at S!H2. `inputs` records each formula cell that the evaluation reads,
 * as a run gives a reached cell that is not calculated.
 */
export function calc(text: string, options: CalcOptions = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: options.cells ?? GRID }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const at = { row: 1, col: 7 };
  const names = nameResolver({ source, sheet: 'S', counter });
  const inputs: string[] = [];
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => {
      inputs.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const profile = options.profile === null ? undefined : (options.profile ?? ALL);
  const functions = options.functions ?? new Map([...discrete(), ...entries({ profile })]);
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps, inputs };
}

/** The value of formula text as text. */
export const value = (text: string, options?: CalcOptions): string => calc(text, options).value;

/**
 * Expect the value of formula text to be a number within `relative` of `expected`. Each
 * expected number comes from exact fractions or 60-digit decimals, worked out apart from the
 * engine.
 */
export function near(text: string, expected: number, relative = 1e-13): void {
  const got = value(text);
  const error = Math.abs(Number(got) - expected);
  if (!(error <= relative * Math.abs(expected)))
    throw new Error(`${text} gave ${got}, not ${expected} within ${relative}`);
  expect(error).toBeLessThanOrEqual(relative * Math.abs(expected));
}

/** The refusal text of a call of `name`. */
export const refused = (name: string) => `function-not-calculated ${name}`;
