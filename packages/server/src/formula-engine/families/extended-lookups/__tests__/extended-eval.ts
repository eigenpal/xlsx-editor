/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Evaluate a single formula over a memory source with only the extension lookup entries.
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
 * Evaluate formula text at S!H2 over the cells of sheet S, with the lookup entries as the
 * functions. Gives the value as text, the steps, the observed reads and the source calls.
 */
export function evalExt(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = {},
  limits: Partial<EngineLimits> = {}
) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells }], []);
  const counter = new RunCounter(resolveEngineLimits(limits));
  const at = { row: 1, col: 7 };
  const reads: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    observe: (input) => reads.push(readText(input)),
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: entries(),
  });
  return { value: show(result), steps: counter.steps, reads, calls: source.calls };
}

/** The value of formula text at S!H2 as text. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  evalExt(text, cells).value;

/** A column of cells from row 1: A1, A2, ... An undefined value is no cell. */
export const column = (values: readonly (MemoryCell | undefined)[], col = 'A') =>
  Object.fromEntries(
    values.flatMap((v, i) => (v === undefined ? [] : [[`${col}${i + 1}`, v] as const]))
  );

/**
 * A grid: A1:A6 = 10, 30, 20, 30, (none), 50; B1:B6 = a to f; C1:C6 = 1 to 6;
 * A8:F8 = 10, 30, 20, 30, 40, 50; A9:F9 = u to z; K1:K4 = apple, Apricot, banana, apple pie.
 */
export const GRID: Readonly<Record<string, MemoryCell>> = {
  ...column([10, 30, 20, 30, undefined, 50]),
  ...column(['a', 'b', 'c', 'd', 'e', 'f'], 'B'),
  ...column([1, 2, 3, 4, 5, 6], 'C'),
  ...column(['apple', 'Apricot', 'banana', 'apple pie'], 'K'),
  A8: 10,
  B8: 30,
  C8: 20,
  D8: 30,
  E8: 40,
  F8: 50,
  A9: 'u',
  B9: 'v',
  C9: 'w',
  D9: 'x',
  E9: 'y',
  F9: 'z',
};
