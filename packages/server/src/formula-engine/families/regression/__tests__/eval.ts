/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the statistical regression family: evaluate formula text at one cell of a
// memory sheet, with the entries of the family added through the `functions` of the evaluation.
import { expect } from 'bun:test';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions/table';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

/**
 * The cells of sheet S: the data `A1:A5` (1, 3, 5, 7, 9), `B1:B5` (2, 4, 6, 8, 10), `C1:C3`
 * (1, "a", 3), `D1` and `D3` (2 and 6, no `D2`), `E1:E3` (TRUE, 2, 3), `F1:F3` (1, #DIV/0!, 3),
 * `G1:G3` ("4", 1, 2), and the probes: `Y1:Y3` (1, 2, 3), `Z1` no cell, `Z2` TRUE, `Z3` "2",
 * `Z4` "x", `Z5` #N/A.
 */
export const GRID: Readonly<Record<string, MemoryCell>> = {
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B1: 2,
  B2: 4,
  B3: 6,
  B4: 8,
  B5: 10,
  C1: 1,
  C2: 'a',
  C3: 3,
  D1: 2,
  D3: 6,
  E1: true,
  E2: 2,
  E3: 3,
  F1: 1,
  F2: { error: '#DIV/0!' },
  F3: 3,
  G1: '4',
  G2: 1,
  G3: 2,
  Y1: 1,
  Y2: 2,
  Y3: 3,
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
};

/**
 * Evaluate `text` at S!H2 over `cells`, with `functions` (the family by default), and give the
 * result as text with the steps that it counted.
 */
export function run(
  text: string,
  options: {
    cells?: Readonly<Record<string, MemoryCell>>;
    limits?: Partial<EngineLimits>;
    functions?: ReadonlyMap<string, FunctionEntry> | null;
  } = {}
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: options.cells ?? GRID }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 1, col: 7 };
  const references = rangeReader({ source, sheet: 'S', ...at, counter, name: names.resolve });
  const functions = options.functions === undefined ? entries() : options.functions;
  const context = { sheet: 'S', ...at, counter, references };
  const result = evaluateTree(read.tree, functions ? { ...context, functions } : context);
  return { value: show(result), steps: counter.steps };
}

/** The value of `text` at S!H2 over the grid, as text. */
export const value = (text: string) => run(text).value;

/** Each formula and its value as text. */
export function expectAll(cases: readonly (readonly [string, string])[]) {
  for (const [formula, want] of cases) expect([formula, value(formula)]).toEqual([formula, want]);
}

/**
 * Each formula and a number near the expected one. A literal written as text, such as the
 * example "23.72902583" of a subclause, is rounded at its last digit: the result is within half
 * a unit of that digit. A number, such as `8 / 9`, is the plain arithmetic of a rule: the result
 * is within a relative 1e-12 of it, as the order of the double arithmetic can differ.
 */
export function expectNear(cases: readonly (readonly [string, number | string])[]) {
  for (const [formula, want] of cases) {
    const text = value(formula);
    const got = Number(text);
    expect([formula, Number.isNaN(got) ? text : 'number']).toEqual([formula, 'number']);
    const literal = typeof want === 'string';
    const expected = Number(want);
    const decimals = literal ? (want.split('.')[1] ?? '').length : 0;
    const tolerance = literal ? 0.5 * 10 ** -decimals * (1 + 1e-9) : 1e-12 * Math.abs(expected);
    const near = Math.abs(got - expected) <= Math.max(tolerance, Number.MIN_VALUE);
    expect([formula, near ? 'near' : got]).toEqual([formula, 'near']);
  }
}
