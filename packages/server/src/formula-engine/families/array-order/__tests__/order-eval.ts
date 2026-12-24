/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the array order family: evaluate formula text at S!H20 over a memory source,
// with the family as the connected functions of the evaluation. The result comes back as text,
// with the steps, the observed reads and the formula inputs that the evaluation reached.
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

/** Evaluate formula text at S!H20 over the cells of sheet S, with the family as functions. */
export function evalA(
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
  evalA(text, cells).value;

/** Cells of column `col` from row 1 down. An undefined value is no cell. */
export const down = (col: string, values: readonly (MemoryCell | undefined)[]) =>
  Object.fromEntries(
    values.flatMap((v, i) => (v === undefined ? [] : [[`${col}${i + 1}`, v] as const]))
  );

/** Each item of a call that gives an array of `rows` x `cols`, as INDEX reads it. */
export function items(
  call: string,
  rows: number,
  cols: number,
  cells?: Readonly<Record<string, MemoryCell>>
): string[][] {
  const out: string[][] = [];
  for (let r = 1; r <= rows; r += 1) {
    const line: string[] = [];
    for (let c = 1; c <= cols; c += 1) line.push(value(`INDEX(${call},${r},${c})`, cells));
    out.push(line);
  }
  return out;
}

/** The shape check of an array call: the item past the last row and column is `#REF!`. */
export function shape(
  call: string,
  rows: number,
  cols: number,
  cells?: Record<string, MemoryCell>
) {
  return [
    value(`INDEX(${call},${rows + 1},1)`, cells),
    value(`INDEX(${call},1,${cols + 1})`, cells),
  ];
}
