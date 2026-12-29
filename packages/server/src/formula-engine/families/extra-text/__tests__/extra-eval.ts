/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the extra text family: evaluate formula text at one cell over a memory
// source, with the family entries as the connected functions of `evaluateTree`. The result comes
// back as text, with the steps, the text units, the observed reads and the formula inputs that
// the evaluation reached.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FormulaInput } from '../../../graph';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { entries, type ExtraTextOptions } from '../index';

export interface ExtraEval {
  readonly cells?: Record<string, MemoryCell>;
  readonly options?: ExtraTextOptions;
  readonly limits?: Partial<EngineLimits>;
}

/** The A1 text of an observed read, such as `A1:E1` or `C3`. */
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
 * Evaluate formula text at S!H20 over the cells of sheet S, with the family as the connected
 * functions. A formula cell input is recorded in `events` and is unsupported, as a run gives a
 * reached cell that is not calculated.
 */
export function evalX(text: string, run: ExtraEval = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = { row: 19, col: 7 };
  const source = memorySource([{ name: 'S', cells: run.cells ?? {} }]);
  const counter = new RunCounter(resolveEngineLimits(run.limits));
  const events: string[] = [];
  const reads: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const references = rangeReader({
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
  const functions = entries(run.options ?? {});
  const result = evaluateTree(read.tree, { sheet: 'S', ...at, counter, references, functions });
  return { value: show(result), steps: counter.steps, text: counter.textUnits, events, reads };
}

/** The value of formula text with the family, as text. */
export const value = (text: string, cells?: Record<string, MemoryCell>) =>
  evalX(text, cells ? { cells } : {}).value;

/** One row of cells from column A: A<row>, B<row>, ... An undefined value is no cell. */
export const across = (row: number, values: readonly (MemoryCell | undefined)[]) =>
  Object.fromEntries(
    values.flatMap((v, i) =>
      v === undefined ? [] : [[`${formatCellRef({ row: row - 1, col: i })}`, v] as const]
    )
  );

/** The text of a long run of one code unit, built by the test, never by a formula count. */
export const run = (unit: string, count: number) =>
  Array.from({ length: count }, () => unit).join('');
