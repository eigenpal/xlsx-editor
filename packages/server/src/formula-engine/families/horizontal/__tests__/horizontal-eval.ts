/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the horizontal lookup family: evaluate formula text at one cell over a memory
// source, with the family as the connected functions of the evaluation. The result comes back
// as text, with the steps, the observed reads, and the formula inputs that it reached.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FormulaInput } from '../../../graph';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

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
 * reached cell that is not calculated. Each observed read is in `reads`, in order.
 */
export function evalH(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = {},
  limits?: Partial<EngineLimits>
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }], []);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const at = { row: 19, col: 7 };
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
  });
  return { value: show(result), steps: counter.steps, events, reads };
}

/** The value of formula text at S!H20 as text. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  evalH(text, cells).value;

/** One row of cells from column A: A<row>, B<row>, ... An undefined value is no cell. */
export const across = (row: number, values: readonly (MemoryCell | undefined)[]) =>
  Object.fromEntries(
    values.flatMap((v, i) =>
      v === undefined ? [] : [[`${formatCellRef({ row: row - 1, col: i })}`, v] as const]
    )
  );
