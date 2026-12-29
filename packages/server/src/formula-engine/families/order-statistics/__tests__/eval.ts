/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the order statistics family: evaluate formula text at one cell of a memory
// sheet, with the entries of the family added through the `functions` of the evaluation.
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
 * The cells of sheet S: the data `A1:A5` (1, 3, 5, 7, 9), `B3` = 0, `C1` = "1.5", a formula `D1`
 * whose stored value is "", `E1` = 0, `J1:J3` (1, #DIV/0!, 3), `K1:O1` (7, 3.5, 3.5, 1, 2),
 * `P2` = TRUE, `P3` = FALSE, `Y1:Y3` (1, 2, 3), and the probes: `Z1` no cell, `Z2` TRUE, `Z3`
 * "2", `Z4` "x", `Z5` #N/A.
 */
export const GRID: Readonly<Record<string, MemoryCell>> = {
  A1: 1,
  A2: 3,
  A3: 5,
  A4: 7,
  A5: 9,
  B3: 0,
  C1: '1.5',
  D1: { f: '""', stored: { kind: 'string', text: '' } },
  E1: 0,
  J1: 1,
  J2: { error: '#DIV/0!' },
  J3: 3,
  K1: 7,
  L1: 3.5,
  M1: 3.5,
  N1: 1,
  O1: 2,
  P2: true,
  P3: false,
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
