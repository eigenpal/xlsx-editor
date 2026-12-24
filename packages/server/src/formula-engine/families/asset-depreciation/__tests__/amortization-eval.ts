/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the asset depreciation family: evaluate formula text at H2 of a memory sheet,
// with the family added to the function map as a connected run adds it (`EvalContext.functions`).
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries, type AmortizationGap } from '../index';

/** Y1 holds 1/6, Z3 the text "2", Z5 #N/A; Z1 has no cell. */
const CELLS: Readonly<Record<string, MemoryCell>> = Object.freeze<Record<string, MemoryCell>>({
  Y1: 1 / 6,
  Z3: '2',
  Z5: { error: '#N/A' },
});

export interface EvalOptions {
  readonly limits?: Partial<EngineLimits>;
  /** The date system of the workbook (`date1904` of `CT_WorkbookPr`). False by default. */
  readonly date1904?: boolean;
  /** Add the family to the function map. True by default; false is the control. */
  readonly family?: boolean;
}

/** Evaluate formula text: its result as text, the run steps, and the gaps of open calls. */
export function evaluate(text: string, options: EvalOptions = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells: CELLS }]);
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
  const gaps: AmortizationGap[] = [];
  const functions = entries({
    date1904: options.date1904,
    onOpen: (_name, gap) => gaps.push(gap),
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    ...(options.family === false ? {} : { functions }),
  });
  return { value: show(result), steps: counter.steps, gaps };
}

/** The value of formula text as text. */
export const value = (text: string, options?: EvalOptions) => evaluate(text, options).value;

/** The value of formula text as a number; NaN when the result is not a number. */
export const number = (text: string, options?: EvalOptions) => {
  const shown = value(text, options);
  return /^-?\d/.test(shown) ? Number(shown) : Number.NaN;
};
