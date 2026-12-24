/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the extra dates family: evaluate formula text at S!H2 with the entries of the
// family, and optionally the cash flow and calendar families, as the connected functions of the
// evaluation (`evaluateTree`, `functions`), over a small memory sheet.
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import type { Calendar } from '../../calendar/serial';
import {
  entries,
  profileOf,
  type ExtraDatesOptions,
  type ExtraFunction,
  type ExtraGap,
} from '../index';

export const STRICT_1900: Calendar = { dateSystem: '1900', conformance: 'strict' };
export const TRANSITIONAL_1900: Calendar = { dateSystem: '1900', conformance: 'transitional' };
export const STRICT_1904: Calendar = { dateSystem: '1904', conformance: 'strict' };

/** Each function, accepted with its stated signature. */
export const ALL = profileOf(['DAYS', 'ISOWEEKNUM', 'PDURATION', 'RRI']);

/**
 * The grid: Z1 is empty, Z2 TRUE, Z3 the text "2", Z4 the text "x", Z5 `#N/A`; Y1:Y3 are 1, 2
 * and 3; E1:E2 the serial dates of 2006-01-02 and 2006-01-16 in the 1900 date system; T1 the
 * date text "2006-01-16".
 */
export const GRID: Record<string, MemoryCell> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  E1: 38719,
  E2: 38733,
  T1: '2006-01-16',
};

export interface EvalOptions extends ExtraDatesOptions {
  readonly limits?: Partial<EngineLimits>;
  /** More entries, such as another family, merged before the family. */
  readonly more?: ReadonlyMap<string, FunctionEntry>;
}

/** Evaluate formula text: its value as text, its run steps, and the gaps of open calls. */
export function evaluate(
  text: string,
  options: EvalOptions = { profile: ALL, calendar: STRICT_1900 }
) {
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
  const gaps: [ExtraFunction, ExtraGap][] = [];
  const functions = new Map([
    ...(options.more ?? []),
    ...entries({ ...options, onOpen: (name, gap) => gaps.push([name, gap]) }),
  ]);
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps, gaps };
}

/** The value of formula text as text. */
export const value = (text: string, options?: EvalOptions) => evaluate(text, options).value;

/** The value of formula text as a number; NaN when it is not a number. */
export const number = (text: string, options?: EvalOptions) => {
  const shown = value(text, options);
  return /^-?\d/.test(shown) ? Number(shown) : Number.NaN;
};
