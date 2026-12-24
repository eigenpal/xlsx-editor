/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the lookup and reference family: evaluate formula text at one cell over a
// memory source, with the family as the connected functions of the evaluation. The result comes
// back as text, with the steps, the observed reads, and the source calls that it took.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import type { SharedRanges } from '../../../criteria/shared-ranges';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FormulaInput } from '../../../graph';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell, type MemoryName } from '../../../__tests__/memory-source';
import { entries } from '../index';

export interface EvalOptions {
  readonly limits?: Partial<EngineLimits>;
  /** The formula cell, 0-based. S!H2 by default. */
  readonly at?: { readonly row: number; readonly col: number };
  readonly names?: readonly MemoryName[];
  /** The store of a pass, for calls that read the same cells. */
  readonly shared?: SharedRanges;
}

/** The A1 text of an observed read, such as `A1:A5` or `B3`. */
function readText(input: FormulaInput): string {
  return input.areas
    .map((a) => {
      const from = formatCellRef({ row: a.top, col: a.left });
      const to = formatCellRef({ row: a.bottom, col: a.right });
      return from === to ? from : `${from}:${to}`;
    })
    .join(',');
}

/**
 * Evaluate formula text at S!H2 over the cells of sheet S, with the family as the connected
 * functions. A formula cell input is recorded in `events` and is unsupported, as a run gives a
 * reached cell that is not calculated. Each observed read is in `reads`, in order.
 */
export function evalRef(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = {},
  options: EvalOptions = {}
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }], options.names ?? []);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const at = options.at ?? { row: 1, col: 7 };
  const events: string[] = [];
  const reads: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    observe: (input) => reads.push(readText(input)),
    input: (_ref, _cell, subject) => {
      events.push(subject);
      return unsupported('input-not-calculated', subject);
    },
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: entries(),
    ...(options.shared ? { shared: options.shared } : {}),
  });
  return { value: show(result), steps: counter.steps, events, reads, calls: source.calls };
}

/** The value of formula text at S!H2 as text. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  evalRef(text, cells).value;

/** A column of cells from row 1: A1, A2, ... An undefined value is no cell. */
export const column = (values: readonly (MemoryCell | undefined)[], col = 'A') =>
  Object.fromEntries(
    values.flatMap((v, i) => (v === undefined ? [] : [[`${col}${i + 1}`, v] as const]))
  );

/**
 * The probe cells of each case: Z1 no cell, Z2 TRUE, Z3 the text "2", Z4 the text "x", Z5 the
 * error #N/A, and Y1:Y3 = 1, 2, 3. A range of Y meets the formula row 2 at Y2.
 */
export const PROBES: Readonly<Record<string, MemoryCell>> = {
  Z2: true,
  Z3: '2',
  Z4: 'x',
  Z5: { error: '#N/A' },
  Y1: 1,
  Y2: 2,
  Y3: 3,
};

/** A grid: A1:A5 = 1,3,5,7,9; B1:B5 = a,b,a,b,c; A8:E8 = 1,3,5,7,9; A9:E9 = a to e. */
export const GRID: Readonly<Record<string, MemoryCell>> = {
  ...PROBES,
  ...column([1, 3, 5, 7, 9]),
  ...column(['a', 'b', 'a', 'b', 'c'], 'B'),
  A8: 1,
  B8: 3,
  C8: 5,
  D8: 7,
  E8: 9,
  A9: 'a',
  B9: 'b',
  C9: 'c',
  D9: 'd',
  E9: 'e',
};
