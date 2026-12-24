/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers of the matrix family: evaluate formula text at S!H9 over a memory sheet S, with the
// family as the connected function table of the evaluator (`EvalContext.functions`). A whole array
// result reaches a test entry, `ZPROBE`, whose parameter takes several values, as it reaches INDEX
// or SUM. The entry keeps the value. It exists only in these tests.
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import { eager, MANY, type FunctionArg, type FunctionEntry } from '../../../functions/table';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

export interface RunOptions {
  readonly limits?: Partial<EngineLimits>;
  readonly cells?: Readonly<Record<string, MemoryCell>>;
}

/** The result of formula text at S!H9, the steps of the run, and the argument of `ZPROBE`. */
export function run(text: string, options: RunOptions = {}) {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const source = memorySource([{ name: 'S', cells: options.cells ?? {} }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const names = nameResolver({ source, sheet: 'S', counter });
  const at = { row: 8, col: 7 };
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, _cell, subject) => unsupported('input-not-calculated', subject),
  });
  let probed: FunctionArg = null;
  const functions = new Map<string, FunctionEntry>(entries());
  functions.set(
    'ZPROBE',
    eager(1, 1, MANY, ([arg]) => {
      probed = arg!;
      return { kind: 'number', value: 0 };
    })
  );
  const result = evaluateTree(read.tree, {
    functions,
    sheet: 'S',
    ...at,
    counter,
    references: reader,
  });
  return { value: show(result), steps: counter.steps, probed: probed as FunctionArg };
}

/** The value of formula text at S!H9 as text: a number, an error, or a reason. */
export const value = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  run(text, cells ? { cells } : {}).value;

/** The whole result of `text` where several values are expected: `rows x cols: items`, or a stop. */
export function whole(text: string, cells?: Readonly<Record<string, MemoryCell>>): string {
  const { probed } = run(`ZPROBE(${text})`, cells ? { cells } : {});
  if (probed === null || probed.kind === 'empty' || probed.kind === 'reference')
    return 'no array result';
  if (probed.kind !== 'array') return show(probed);
  return `${probed.rows}x${probed.cols}: ${probed.items.map(show).join(' ')}`;
}
