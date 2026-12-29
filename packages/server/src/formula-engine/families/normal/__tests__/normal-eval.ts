/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the normal family: evaluate formula text at one cell over a memory source,
// with the family entries as the connected functions of `evaluateTree`.
import { expect } from 'bun:test';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries } from '../index';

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

export interface NormalEval {
  readonly cells?: Record<string, MemoryCell>;
  readonly limits?: Partial<EngineLimits>;
  /** The formula cell, 0-based; S!H2 by default, so Y1:Y3 intersects at Y2. */
  readonly at?: { readonly row: number; readonly col: number };
}

/** Evaluate formula text with the normal family: the value as text, and the steps it took. */
export function evalNormal(text: string, run: NormalEval = {}) {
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
  const functions = entries();
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps };
}

/** The value of formula text with the normal family, as text. */
export const value = (text: string, run: NormalEval = {}) => evalNormal(text, run).value;

/**
 * Expect a number within `relative` of `want`. The rule of each call site names why. An example
 * of ECMA-376 states fewer digits than a double.
 */
export function near(text: string, want: number, relative: number, run: NormalEval = {}) {
  const got = value(text, run);
  const n = Number(got);
  const ok = got !== '' && Number.isFinite(n) && Math.abs(n - want) <= relative * Math.abs(want);
  expect([text, ok ? 'near' : got]).toEqual([text, 'near']);
}

/** Expect a number within `absolute` of `want`, for a residual or a value near 0. */
export function within(text: string, want: number, absolute: number, run: NormalEval = {}) {
  const got = value(text, run);
  const n = Number(got);
  const ok = got !== '' && Number.isFinite(n) && Math.abs(n - want) <= absolute;
  expect([text, ok ? 'within' : got]).toEqual([text, 'within']);
}
