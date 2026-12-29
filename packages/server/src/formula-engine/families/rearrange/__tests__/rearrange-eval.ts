/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the rearrange family: evaluate formula text at one cell over a memory source,
// with the family as the connected functions. `evalR` gives the value of the cell, where one
// value is expected. `arrayR` gives the value of the root in an argument that takes several
// values, written as an array constant, so a test sees the exact shape and each item.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import { unsupported } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import {
  CapReached,
  RunCounter,
  resolveEngineLimits,
  type EngineLimits,
} from '../../../engine-limits';
import { evaluateTree, evaluateValue, type EvalContext, type StackValue } from '../../../evaluate';
import type { FormulaInput } from '../../../graph';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

/** The A1 text of an observed read, such as `A1:C2` or `B3`. */
function readText(input: FormulaInput): string {
  return input.areas
    .map((a) => {
      const from = formatCellRef({ row: a.top, col: a.left });
      const to = formatCellRef({ row: a.bottom, col: a.right });
      return from === to ? from : `${from}:${to}`;
    })
    .join(',');
}

/** The evaluation context at S!H20 over the cells of sheet S, with the family as functions. */
function setup(cells: Readonly<Record<string, MemoryCell>>, limits?: Partial<EngineLimits>) {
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
  const context: EvalContext = {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: entries(),
  };
  return { context, counter, events, reads };
}

const parse = (text: string) => {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  return read.tree;
};

/** The value of the formula cell, with its steps, reads and reached formula inputs. */
export function evalR(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = {},
  limits?: Partial<EngineLimits>
) {
  const { context, counter, events, reads } = setup(cells, limits);
  const result = evaluateTree(parse(text), context);
  return { value: show(result), steps: counter.steps, events, reads };
}

/** A value as text: an array as `{a,b;c,d}`, each item as `show` writes it. */
function written(value: StackValue): string {
  if (value.kind === 'array') {
    const rows: string[] = [];
    for (let r = 0; r < value.rows; r += 1)
      rows.push(
        value.items
          .slice(r * value.cols, (r + 1) * value.cols)
          .map((item) => show(item))
          .join(',')
      );
    return `{${rows.join(';')}}`;
  }
  if (value.kind === 'reference') return 'reference';
  if (value.kind === 'empty') return 'empty';
  return show(value);
}

/**
 * The value of the formula root in an argument that takes several values, as text, with its
 * steps and reads. A cap gives `limit`.
 */
export function arrayR(
  text: string,
  cells: Readonly<Record<string, MemoryCell>> = {},
  limits?: Partial<EngineLimits>
) {
  const { context, counter, events, reads } = setup(cells, limits);
  const tree = parse(text);
  let value: string;
  try {
    value = written(evaluateValue(tree, tree.root, 'many', context));
  } catch (error) {
    if (!(error instanceof CapReached)) throw error;
    value = 'limit';
  }
  return { value, steps: counter.steps, events, reads };
}

/** The array of formula text as text. */
export const array = (text: string, cells?: Readonly<Record<string, MemoryCell>>) =>
  arrayR(text, cells).value;

/** One row of cells from column A: A<row>, B<row>, ... An undefined value is no cell. */
export const across = (row: number, values: readonly (MemoryCell | undefined)[]) =>
  Object.fromEntries(
    values.flatMap((v, i) =>
      v === undefined ? [] : [[`${formatCellRef({ row: row - 1, col: i })}`, v] as const]
    )
  );
