/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the database family: evaluate formula text at one cell of a memory source
// through `evaluateTree`, with the database entries and the criteria entries as the connected
// functions of the evaluation. The shared function table is not changed. A formula cell input
// reads its stored value, or `input-not-calculated` without one.
import { unsupported, type FormulaResult } from '../../../../formula/formula-values';
import { parseFormulaText } from '../../../../formula/parser';
import { criteriaFunctions } from '../../../criteria/conditional';
import { RunCounter, resolveEngineLimits, type EngineLimits } from '../../../engine-limits';
import { evaluateTree } from '../../../evaluate';
import type { FunctionEntry } from '../../../functions';
import { nameResolver } from '../../../names';
import { rangeReader } from '../../../range-reads';
import { show } from '../../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../../__tests__/memory-source';
import { entries } from '../index';

export interface DatabaseRun {
  /** The result as `show` writes it, with the gap of an open call after it. */
  readonly text: string;
  readonly result: FormulaResult | { status: 'limit' };
  readonly steps: number;
  /** The formula cell inputs that the evaluation read, in order. */
  readonly events: readonly string[];
}

/** The connected functions of a test: the database family and the criteria family. */
export function testFunctions(gaps: string[] = []): ReadonlyMap<string, FunctionEntry> {
  return new Map([
    ...criteriaFunctions({ onOpen: (name, gap) => void gaps.push(`${name} ${gap}`) }),
    ...entries({ onOpen: (name, gap) => void gaps.push(`${name} ${gap}`) }),
  ]);
}

/** Evaluate `text` at `at` (S!H2 by default) over the cells of sheet S. */
export function evalDb(
  text: string,
  cells: Record<string, MemoryCell>,
  options: {
    readonly limits?: Partial<EngineLimits>;
    readonly at?: { row: number; col: number };
  } = {}
): DatabaseRun {
  const read = parseFormulaText(text);
  if (!read.ok) throw new Error(`parse ${text}`);
  const at = options.at ?? { row: 1, col: 7 };
  const source = memorySource([{ name: 'S', cells }]);
  const counter = new RunCounter(resolveEngineLimits(options.limits));
  const events: string[] = [];
  const gaps: string[] = [];
  const names = nameResolver({ source, sheet: 'S', counter });
  const reader = rangeReader({
    source,
    sheet: 'S',
    ...at,
    counter,
    name: names.resolve,
    input: (_ref, cell, subject) => {
      events.push(subject);
      return cell.stored ?? unsupported('input-not-calculated', subject);
    },
  });
  const result = evaluateTree(read.tree, {
    sheet: 'S',
    ...at,
    counter,
    references: reader,
    functions: testFunctions(gaps),
  });
  const shown = show(result);
  return {
    text: gaps.length > 0 ? `${shown} (${gaps.join(', ')})` : shown,
    result,
    steps: counter.steps,
    events,
  };
}

/** The result text of `text` at S!H2. */
export const db = (text: string, cells: Record<string, MemoryCell>) => evalDb(text, cells).text;

/** The number of a result, or NaN when it is no number. */
export function numberOf(run: DatabaseRun): number {
  const r = run.result;
  return 'kind' in r && r.kind === 'number' ? r.value : Number.NaN;
}
