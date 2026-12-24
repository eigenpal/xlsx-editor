/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the bond family: evaluate formula text at one cell of a memory sheet, with the
// family added to the function map as a connected run adds it (`EvalContext.functions`).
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
 * The probe cells of the measured sheet: Z1 has no cell, Z2 TRUE, Z3 the text "2", Z4 the text
 * "x", Z5 #N/A; Y1:Y3 hold 1, 2, 3. The measured sheet writes Z5 as a formula; here it is the
 * value of that formula.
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
});

export interface EvalOptions {
  /** The formula cell, as a zero-based row and column. H2 by default. */
  readonly at?: { readonly row: number; readonly col: number };
  readonly cells?: Readonly<Record<string, MemoryCell>>;
  readonly limits?: Partial<EngineLimits>;
  /** The date system of the workbook (`date1904` of `CT_WorkbookPr`). False by default. */
  readonly date1904?: boolean;
  /** Add the family to the function map. True by default; false is the control. */
  readonly family?: boolean;
}

/** The cell at an address such as `H2` or `AB10`, as `at`. */
export function cellAt(address: string) {
  const match = /^([A-Z]+)(\d+)$/.exec(address);
  if (!match) throw new Error(`address ${address}`);
  let col = 0;
  for (const letter of match[1]!) col = col * 26 + letter.charCodeAt(0) - 64;
  return { row: Number(match[2]) - 1, col: col - 1 };
}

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
    ...(options.family === false ? {} : { functions: entries({ date1904: options.date1904 }) }),
  });
  return { value: show(result), steps: counter.steps };
}

/** The value of formula text as text. */
export const value = (text: string, options?: EvalOptions) => evaluate(text, options).value;

/** The value of formula text as a number; NaN when the result is not a number. */
export const number = (text: string, options?: EvalOptions) => {
  const shown = value(text, options);
  return /^-?\d/.test(shown) ? Number(shown) : Number.NaN;
};
