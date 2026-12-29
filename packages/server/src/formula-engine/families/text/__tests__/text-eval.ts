/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the scalar text family: evaluate formula text at one cell over a memory
// source, with the family entries as the connected functions of `evaluateTree`.
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries, type TextFamilyOptions, type TextLocale } from '../index';

/** A locale with "." and ",", "$" first, and "-" before a negative amount. */
export const DOT: TextLocale = {
  decimal: '.',
  group: ',',
  currency: '$',
  currencyAfter: false,
  currencySpace: false,
  negative: 'minus-first',
};

/**
 * The probe cells: Z1 is empty, Z2 is TRUE, Z3 is the text "2", Z4 is the
 * text "x", Z5 is #N/A, and Y1:Y3 hold 1, 2 and 3.
 */
export const PROBES: Record<string, MemoryCell> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
};

export interface TextEval {
  readonly cells?: Record<string, MemoryCell>;
  readonly options?: TextFamilyOptions;
  readonly limits?: Partial<EngineLimits>;
  /** The formula cell, 0-based; S!H2 by default, so Y1:Y3 meets row 2. */
  readonly at?: { readonly row: number; readonly col: number };
}

/** Evaluate formula text with the text family; the value as text, with the steps it took. */
export function evalText(text: string, run: TextEval = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = run.at ?? { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells: run.cells ?? PROBES }]);
  const counter = new RunCounter(resolveEngineLimits(run.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const functions = entries(run.options ?? {});
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps, text: counter.textUnits };
}

/** The value of formula text with the text family and the `DOT` locale, as text. */
export const value = (text: string, run: TextEval = {}) =>
  evalText(text, { options: { locale: DOT, dateSystem: '1900' }, ...run }).value;

/** The value of formula text with the text family and no option, as text. */
export const bare = (text: string, cells?: Record<string, MemoryCell>) =>
  evalText(text, { options: {}, ...(cells ? { cells } : {}) }).value;
