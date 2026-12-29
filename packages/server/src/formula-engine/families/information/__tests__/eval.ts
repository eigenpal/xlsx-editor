/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the information family: evaluate formula text at one cell of a memory sheet,
// with the family added to the function map as a connected run adds it (`EvalContext.functions`).
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

/**
 * The synthetic sheet of the cases: Z1 has no cell, Z2 TRUE, Z3 the text "2", Z4 the
 * text "x", Z5 #N/A; Y1:Y3 hold 1, 2, 3; A1:A5 hold 1, 3, 5, 7, 9; B1:B5 hold a, b, a, b, c.
 */
export const PROBES: Readonly<Record<string, MemoryCell>> = Object.freeze<
  Record<string, MemoryCell>
>({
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
});

export interface EvalOptions {
  /** The formula cell, as a zero-based row and column. H2 by default. */
  readonly at?: { readonly row: number; readonly col: number };
  readonly cells?: Readonly<Record<string, MemoryCell>>;
  readonly limits?: Partial<EngineLimits>;
  /** Add the family to the function map. True by default; false is the control. */
  readonly family?: boolean;
}

/** The cell at a column letter and a one-based row, as `at`. */
export const cellAt = (col: string, row: number) => ({ row: row - 1, col: col.charCodeAt(0) - 65 });

/** Evaluate formula text, and give its result as text with the work that it took. */
export function evaluate(text: string, options: EvalOptions = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = options.at ?? { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells: options.cells ?? PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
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
    ...(options.family === false ? {} : { functions: entries() }),
  });
  return {
    value: show(result),
    steps: counter.steps,
    reads: reader.work.cellReads + reader.work.positions,
    calls: source.calls,
  };
}

/** The value of formula text as text. */
export const value = (text: string, options?: EvalOptions) => evaluate(text, options).value;
