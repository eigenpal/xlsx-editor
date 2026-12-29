/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the extra-tests family: evaluate formula text at one cell over a memory sheet.
// The connected function table of the evaluator (`EvalContext.functions`) has the family and the
// distributions family, so a case can compare an extension call with the legacy call it reuses.
//
// The sheet S has the probe cells of the family cases: Z1 has no cell, Z2 is TRUE, Z3 is the text
// "2", Z4 is the text "x", Z5 is #N/A, and Y1:Y3 are 1, 2 and 3. A1:A5 are 1, 3, 5, 7 and 9, and
// B1:B5 are the texts a, b, a, b and c. The formula cell is S!H2, so a reference to Y1:Y3 meets Y2.
//
// Expected values are literals in each test, never computed by the code under test. A number
// compares by an explicit rule: `exact`, or a relative or absolute tolerance that the test states.
import { expect } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries as distributions } from '../../distributions';
import { entries } from '../index';

/** The function table of each run: the distributions family, then this family. */
const TABLE = new Map([...distributions(), ...entries()]);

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

/** The result of formula text at S!H2, with the steps that the run counted. */
export function run(
  text: string,
  options: {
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
    functions: TABLE,
    sheet: 'S',
    ...at,
    counter,
    references: reader,
  });
  return { result, value: show(result), steps: counter.steps };
}

/** The value of formula text at S!H2 as text: a number, an error, or a reason. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  run(text, cells ? { cells } : {}).value;

/**
 * One case: formula text, the expected literal, and the rule. `exact` compares the value text;
 * `{ rel }` and `{ abs }` compare a number result within that relative or absolute distance.
 */
export type Rule = 'exact' | { readonly rel: number } | { readonly abs: number };
export type Case = readonly [formula: string, expected: string | number, rule?: Rule];

/** Whether a case holds: its actual value meets its expected literal by its rule. */
function holds(
  [formula, expected, rule = 'exact']: Case,
  cells?: Readonly<Record<string, MemoryCell>>
) {
  const actual = value(formula, cells);
  if (typeof expected === 'string' || rule === 'exact')
    return actual === String(expected) ? true : actual;
  const n = Number(actual);
  if (!Number.isFinite(n)) return actual;
  const distance = Math.abs(n - expected);
  const bound = 'rel' in rule ? rule.rel * Math.abs(expected) : rule.abs;
  return distance <= bound ? true : actual;
}

/** Check each case; a failure shows the formula and its actual value. */
export function check(cases: readonly Case[], cells?: Readonly<Record<string, MemoryCell>>): void {
  expect(cases.map((c) => [c[0], holds(c, cells)])).toEqual(cases.map((c) => [c[0], true]));
}
