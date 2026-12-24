/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the calendar family: evaluate formula text at S!H2 with the entries of the
// family as the connected functions of the evaluation (`evaluateTree`, `functions`), over a
// memory source with a small fixed grid of cells.
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries, type Calendar, type CalendarOptions } from '../index';

/** The calendars of the tests. */
export const STRICT_1900: Calendar = { dateSystem: '1900', conformance: 'strict' };
export const TRANSITIONAL_1900: Calendar = { dateSystem: '1900', conformance: 'transitional' };
export const STRICT_1904: Calendar = { dateSystem: '1904', conformance: 'strict' };

/**
 * The grid: Z1 is empty, Z2 TRUE, Z3 the text "2", Z4 the text "x", Z5 `#N/A`; Y1:Y3 are 1, 2
 * and 3; B1:B2 are texts; E1:E2 are the serial dates of 2006-01-02 and 2006-01-16 in the 1900
 * date system; F1:F3 hold a date, a text and an empty cell; G1 a formula cell.
 */
export const GRID: Record<string, MemoryCell> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
  B1: 'a',
  B2: 'b',
  E1: 38719,
  E2: 38733,
  F1: 38719,
  F2: 'a',
  G1: { f: '1+1' },
};

export interface CalcOptions extends CalendarOptions {
  readonly cells?: Record<string, MemoryCell>;
  readonly limits?: Partial<EngineLimits>;
  readonly now?: number;
}

/**
 * Evaluate formula text at S!H2 with the calendar family. `inputs` records each formula cell
 * that the evaluation reads, as a run gives a reached cell that is not calculated.
 */
export function calc(text: string, options: CalcOptions = { calendar: STRICT_1900 }) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: options.cells ?? GRID }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const at = { row: 1, col: 7 };
  const names = nameResolver({ source, sheet: 'S', counter });
  const inputs: string[] = [];
  const references = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => {
      inputs.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const context = {
    sheet: 'S',
    ...at,
    counter,
    references,
    functions: entries(options),
    ...(options.now === undefined ? {} : { now: options.now }),
  };
  const result = evaluateTree(read.tree, context);
  return { value: show(result), steps: counter.steps, text: counter.textUnits, inputs };
}

/** The value of formula text as text, in one calendar. */
export const at =
  (calendar: Calendar, extra: Omit<CalcOptions, 'calendar'> = {}) =>
  (text: string): string =>
    calc(text, { ...extra, calendar }).value;
