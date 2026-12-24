/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the arithmetic family: evaluate formula text at one cell over a memory sheet,
// with the family as the connected function table of the evaluator (`EvalContext.functions`).
//
// The sheet S has the probe cells of the family cases: Z1 has no cell, Z2 is TRUE, Z3 is the text
// "2", Z4 is the text "x", Z5 is #N/A, and Y1:Y3 are 1, 2 and 3. A1:A5 are 1, 3, 5, 7 and 9, and
// B1:B5 are the texts a, b, a, b and c. The formula cell is S!H2, so a reference to Y1:Y3 meets Y2.
//
// Expected values are literals in each test, never computed by the code under test. A number
// compares by an explicit rule: `exact`, or its first `n` significant digits.
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import type { MemoryCell } from '../../../__tests__/memory-source';
import { memorySource } from '../../../__tests__/memory-source';
import { expect } from 'bun:test';
import { show } from '../../../__tests__/function-eval';
import { entries, type ArithmeticOptions } from '../index';

/** The probe cells of sheet S. */
export const PROBES: Readonly<Record<string, MemoryCell>> = {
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
};

/** The result of formula text at S!H2, with the steps and text units that the run counted. */
export function run(
  text: string,
  options: {
    readonly family?: ArithmeticOptions;
    readonly limits?: Partial<EngineLimits>;
    readonly cells?: Readonly<Record<string, MemoryCell>>;
  } = {}
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: options.cells ?? PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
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
    functions: entries(options.family),
    sheet: 'S',
    ...at,
    counter,
    references: reader,
  });
  return { result, value: show(result), steps: counter.steps };
}

/** The value of formula text at S!H2 as text: a number, a quoted text, an error, or a reason. */
export const value = (text: string) => run(text).value;

/** A number result at its first `digits` significant digits, or the text of any other result. */
export function digits(text: string, count = 15): number | string {
  const { result, value: shown } = run(text);
  return 'kind' in result && result.kind === 'number'
    ? Number(result.value.toPrecision(count))
    : shown;
}

/**
 * One case: formula text, the expected literal, and the rule: `exact` compares the value text,
 * and a number compares that many significant digits of the result with the literal.
 */
export type Case = readonly [formula: string, expected: string | number, rule?: 'exact' | number];

/** The actual value of a case by its rule, to compare with its expected literal. */
export function actual([formula, expected, rule = 'exact']: Case): string | number {
  if (rule === 'exact')
    return typeof expected === 'number' ? Number(value(formula)) : value(formula);
  return digits(formula, rule);
}

/** Check each case: the formula and its actual value equal the formula and its expected literal. */
export function check(cases: readonly Case[]): void {
  expect(cases.map((c) => [c[0], actual(c)])).toEqual(cases.map((c) => [c[0], c[1]]));
}
