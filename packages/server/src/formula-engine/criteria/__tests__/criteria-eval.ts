/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helpers for the conditional group: evaluate formula text through the real evaluator with
// the criteria entries in the function table for that one evaluation. The helper puts each entry
// in place, evaluates, and restores the table before it returns, also when the evaluation throws.
import type { EngineLimits } from '../../engine-limits';
import { FUNCTIONS, type FunctionEntry } from '../../functions';
import { evalAt } from '../../__tests__/function-eval';
import type { MemoryCell } from '../../__tests__/memory-source';
import { criteriaFunctions, type CallGap, type CriteriaOptions } from '../conditional';

export interface CriteriaRun {
  /** The result as `show` writes it. */
  readonly value: string;
  readonly steps: number;
  /** The formula cell inputs that the evaluation read, in order. */
  readonly events: readonly string[];
  /** The gap of each open call, as `name gap`. */
  readonly gaps: readonly string[];
}

/** Evaluate `text` at `at` (S!H2 by default) over sheet S with the criteria entries. */
export function evalCriteria(
  text: string,
  cells: Record<string, MemoryCell> = {},
  options: Omit<CriteriaOptions, 'onOpen'> & {
    readonly limits?: Partial<EngineLimits>;
    readonly at?: { row: number; col: number };
  } = {}
): CriteriaRun {
  const gaps: string[] = [];
  const entries = criteriaFunctions({
    ...options,
    onOpen: (name: string, gap: CallGap) => void gaps.push(`${name} ${gap}`),
  });
  // The table is a `Map` at run time. Only this helper changes it, and only for one evaluation.
  const table = FUNCTIONS as Map<string, FunctionEntry>;
  const saved = new Map<string, FunctionEntry | undefined>();
  for (const [name, entry] of entries) {
    saved.set(name, table.get(name));
    table.set(name, entry);
  }
  try {
    const run = evalAt(text, cells, options.limits, options.at);
    return { value: run.value, steps: run.steps, events: run.events, gaps };
  } finally {
    for (const [name, entry] of saved) {
      if (entry === undefined) table.delete(name);
      else table.set(name, entry);
    }
  }
}

/** The value of `text` at S!H2, with the gap of an open call after it. */
export function valueOf(
  text: string,
  cells?: Record<string, MemoryCell>,
  options?: Parameters<typeof evalCriteria>[2]
): string {
  const run = evalCriteria(text, cells, options);
  return run.gaps.length > 0 ? `${run.value} (${run.gaps.join(', ')})` : run.value;
}
