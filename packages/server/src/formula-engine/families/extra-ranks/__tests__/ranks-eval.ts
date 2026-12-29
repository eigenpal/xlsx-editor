/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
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
 * The cells of sheet S: `A1:A5` (1, 3, 5, 7, 9); `B1:B8` (1, 2, 4, 7, 8, 9, 10, 12); `C1:C6`
 * (12, 6, 7, 9, 3, 8); `D1:D4` (1, "x", TRUE, 3); `E1:E3` (1, #DIV/0!, 3); `K1:O1` (7, 3.5,
 * 3.5, 1, 2); `P1:P6` (5, 5, 5, 2, 8, 1); `Q1:Q6` (1, 1, 2, 2, 3, 3); and the probes `Z1` no
 * cell, `Z3` "3", `Z4` "x", `Z5` #N/A.
 */
export const GRID: Readonly<Record<string, MemoryCell>> = {
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B1: 1,
  B2: 2,
  B3: 4,
  B4: 7,
  B5: 8,
  B6: 9,
  B7: 10,
  B8: 12,
  C1: 12,
  C2: 6,
  C3: 7,
  C4: 9,
  C5: 3,
  C6: 8,
  D1: 1,
  D2: 'x',
  D3: true,
  D4: 3,
  E1: 1,
  E2: { error: '#DIV/0!' },
  E3: 3,
  K1: 7,
  L1: 3.5,
  M1: 3.5,
  N1: 1,
  O1: 2,
  P1: 5,
  P2: 5,
  P3: 5,
  P4: 2,
  P5: 8,
  P6: 1,
  Q1: 1,
  Q2: 1,
  Q3: 2,
  Q4: 2,
  Q5: 3,
  Q6: 3,
  Z3: '3',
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

/** A number result at 15 significant digits, so that a test states the decimal result. */
export const digits15 = (text: string) => {
  const v = value(text);
  const n = Number(v);
  return Number.isFinite(n) && v !== '' ? String(Number(n.toPrecision(15))) : v;
};
