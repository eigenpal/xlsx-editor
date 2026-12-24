/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the reductions: evaluate formula text at one cell of sheet S over a memory
// source, with the reductions as the connected functions of the evaluation.
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { listEntries } from '../lists';
import { positionEntries } from '../positions';

import { subtotalEntry, type SubtotalCells } from '../subtotal';

export interface EvalOptions {
  readonly subtotalCells?: SubtotalCells;
  readonly limits?: Partial<EngineLimits>;
  /** The formula cell, 0-based. S!H2 by default. */
  readonly at?: { readonly row: number; readonly col: number };
}

/** The value of `text` as text, with the steps and the text units that it counted. */
export function run(
  text: string,
  cells: Record<string, MemoryCell> = {},
  options: EvalOptions = {}
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = options.at ?? { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const references = rangeReader({ source, sheet: 'S', ...at, counter, name: names.resolve });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references,
    functions: new Map([
      ...listEntries(),
      ...positionEntries(),
      ['SUBTOTAL', subtotalEntry(options.subtotalCells)],
    ]),
  });
  return { value: show(result), steps: counter.steps, text: counter.textUnits };
}

/** The value of `text` as text. */
export const value = (text: string, cells?: Record<string, MemoryCell>, options?: EvalOptions) =>
  run(text, cells, options).value;

/**
 * The shared grid of the cases: A1:A5 = 1, 3, 5, 7, 9; B1:B5 = a, b, a, b, c;
 * C1:D2 = 3, 6; 1, 1; A8:E8 = 1, 3, 5, 7, 9; the probes Z2 = TRUE, Z3 = "2", Z4 = "x",
 * Z5 = #N/A, Y1:Y3 = 1, 2, 3; Z1 holds no cell.
 */
export const GRID: Record<string, MemoryCell> = {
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
  C1: 3,
  D1: 6,
  C2: 1,
  D2: 1,
  A8: 1,
  B8: 3,
  C8: 5,
  D8: 7,
  E8: 9,
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
};
