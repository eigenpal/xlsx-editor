/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the extra F family: evaluate formula text at S!H2 with the entries of the
// family as the connected functions of the evaluation (`evaluateTree`, `functions`), over a
// small memory sheet.
//
// The sheet S: Z1 has no cell, Z2 is TRUE, Z3 is the text "2", Z4 is the text "x", Z5 is #N/A,
// and Y1:Y3 are 1, 2 and 3. D6:D10 and E6:E10 hold the data of the FTEST example of ECMA-376
// Part 1, 18.17.7.128. B1:B6 mix numbers, text, a logical value and an empty cell. F1 is a
// formula cell: a read of it gives `input-not-calculated`, so a case shows whether the call
// evaluated an argument. Expected values are literals in each test, never computed by the code
// under test.
import { expect } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import {
  entries,
  profileOf,
  type ExtraFFunction,
  type ExtraFGap,
  type ExtraFOptions,
} from '../index';

/** Each function, accepted with its stated signature. */
export const ALL = profileOf(['F.DIST', 'F.DIST.RT', 'F.INV', 'F.INV.RT', 'F.TEST']);

export const GRID: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  D6: 6,
  D7: 7,
  D8: 9,
  D9: 15,
  D10: 21,
  E6: 20,
  E7: 28,
  E8: 31,
  E9: 38,
  E10: 40,
  B1: 1,
  B2: 'a',
  B3: 2,
  B4: true,
  B6: 3,
  F1: { f: '1+1', stored: { kind: 'number', value: 2 } },
};

export interface EvalOptions extends ExtraFOptions {
  readonly limits?: Partial<EngineLimits>;
}

/** Evaluate formula text: its value as text, its run steps, and the gaps of open calls. */
export function evaluate(text: string, options: EvalOptions = { profile: ALL }) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: GRID }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const at = { row: 1, col: 7 };
  const names = nameResolver({ source, sheet: 'S', counter });
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const gaps: [ExtraFFunction, ExtraFGap][] = [];
  const functions = entries({ ...options, onOpen: (name, gap) => gaps.push([name, gap]) });
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps, gaps };
}

/** The value of formula text as text. */
export const value = (text: string, options?: EvalOptions) => evaluate(text, options).value;

/**
 * One case: formula text, the expected literal, and the rule. `exact` compares the value text;
 * `{ rel }` and `{ abs }` compare a number result within that relative or absolute distance.
 */
export type Rule = 'exact' | { readonly rel: number } | { readonly abs: number };
export type Case = readonly [formula: string, expected: string | number, rule?: Rule];

function holds([formula, expected, rule = 'exact']: Case) {
  const actual = value(formula);
  if (typeof expected === 'string' || rule === 'exact')
    return actual === String(expected) ? true : actual;
  const n = Number(actual);
  if (!Number.isFinite(n)) return actual;
  const bound = 'rel' in rule ? rule.rel * Math.abs(expected) : rule.abs;
  return Math.abs(n - expected) <= bound ? true : actual;
}

/** Check each case; a failure shows the formula and its actual value. */
export function check(cases: readonly Case[]): void {
  expect(cases.map((c) => [c[0], holds(c)])).toEqual(cases.map((c) => [c[0], true]));
}
