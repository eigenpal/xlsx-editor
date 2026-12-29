/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Test helper: several conditional formulas of one calculation pass over a memory source, with the
// inputs that each one reports. A formula cell has the result that `results` gives, or it waits.
import { parseFormulaText } from '../../../formula/parser';
import type { FormulaResult } from '../../../formula/formula-values';
import { show } from '../../__tests__/function-eval';
import { memorySource, type MemoryCell } from '../../__tests__/memory-source';
import { CapReached, RunCounter, resolveEngineLimits } from '../../engine-limits';
import type { GraphFormula } from '../../graph';
import { evaluateCell } from '../../run';
import { criteriaFunctions } from '../conditional';
import { SharedRanges } from '../shared-ranges';

export interface PassRun {
  readonly value: string;
  readonly steps: number;
  /** Each reported area, as `top,left,bottom,right`, in the order of the reads. */
  readonly reads: readonly string[];
}

export interface Pass {
  readonly shared: SharedRanges;
  /** Results of formula cells, by row and column. A formula cell that is absent waits. */
  readonly results: Map<string, FormulaResult>;
  /** Evaluate with the scans of the pass. */
  run(text: string, maxRunSteps?: number): PassRun;
  /** Evaluate the same formula alone. */
  alone(text: string): PassRun;
}

export const cellKey = (row: number, col: number) => `${row},${col}`;

export function pass(cells: Readonly<Record<string, MemoryCell>>, limit?: number): Pass {
  const source = memorySource([{ name: 'S', cells }]);
  const functions = criteriaFunctions({ readsBeyondReference: true });
  const shared = new SharedRanges(limit);
  const results = new Map<string, FormulaResult>();
  function evaluate(text: string, store?: SharedRanges, maxRunSteps?: number): PassRun {
    const parsed = parseFormulaText(text);
    if (!parsed.ok) throw new Error(`parse ${text}`);
    const formula = {
      available: true,
      type: 'normal',
      tree: parsed.tree,
      ref: { sheet: 'S', row: 5000, col: 30 },
      inputs: [],
    } as unknown as GraphFormula;
    const reads: string[] = [];
    const counter = new RunCounter(resolveEngineLimits(maxRunSteps ? { maxRunSteps } : {}));
    let value: string;
    try {
      const result = evaluateCell(
        source,
        formula,
        counter,
        undefined,
        ({ row, col }) => {
          const known = results.get(cellKey(row, col));
          return known?.kind === 'unsupported' ? undefined : known;
        },
        {
          functions,
          shared: store,
          observe: ({ areas }) =>
            void reads.push(...areas.map((a) => [a.top, a.left, a.bottom, a.right].join(','))),
          pending: ({ row, col }) => !results.has(cellKey(row, col)),
        }
      );
      value = show(result);
    } catch (error) {
      if (!(error instanceof CapReached)) throw error;
      value = 'limit';
    }
    return { value, steps: counter.steps, reads };
  }
  return {
    shared,
    results,
    run: (text, maxRunSteps) => evaluate(text, shared, maxRunSteps),
    alone: (text) => evaluate(text),
  };
}
