/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Connected calculation only. Use newly calculated inputs and proofs
// retained by the same graph. In particular a stored x:v is never a
// prerequisite (CT_Cell, ST_Xstring, ECMA-376 Part 1, 18.3.1.4 and 18.3.1.96).
import { unsupported, type FormulaResult } from '../formula/formula-values';
import {
  type EngineLimits,
  RunCounter,
  resolveEngineLimits,
} from '../formula-engine/engine-limits';
import type { FormulaInput } from '../formula-engine/graph';
import { evaluateCell } from '../formula-engine/run';
import type { FunctionEntry } from '../formula-engine/functions';
import { GraphStopped, type GraphBudget } from './budget';
import { DYNAMIC } from './dynamic';
import { schedule, type CalculationOrder } from './order';
import type { GraphRevision } from './revision';
import type { DeferredTables } from './request/tables';

export interface RunScope {
  readonly targets?: ReadonlySet<number>;
  readonly full?: boolean;
  readonly forceTargets?: boolean;
  readonly dirtySheet?: string;
  readonly deferred?: DeferredTables;
  readonly now?: number;
  readonly limits?: Partial<Pick<EngineLimits, 'maxRunSteps' | 'maxTextCodeUnits'>>;
}
export interface Evaluation {
  readonly results: ReadonlyMap<number, FormulaResult>;
  readonly reads: ReadonlyMap<number, readonly FormulaInput[]>;
  readonly order: CalculationOrder;
  readonly passes: number;
  readonly evaluations: number;
  readonly steps: number;
  readonly textUnits: number;
}

function isPrefix(
  a: readonly FormulaInput[],
  b: readonly FormulaInput[],
  budget: GraphBudget
): boolean {
  if (a.length > b.length) return false;
  for (let i = 0; i < a.length; i++) {
    budget.step();
    const x = a[i]!,
      y = b[i]!;
    if (x.sheet !== y.sheet || x.areas.length !== y.areas.length) return false;
    for (let j = 0; j < x.areas.length; j++) {
      budget.step();
      const p = x.areas[j]!,
        q = y.areas[j]!;
      if (p.top !== q.top || p.left !== q.left || p.bottom !== q.bottom || p.right !== q.right)
        return false;
    }
  }
  return true;
}

// The candidate edges never replace live edges while a run can still
// change its mind. An actual read can expose a new prerequisite or break
// a cycle through a skipped IF argument (18.17.7.147 and 18.17.7.148).
// The length of a chain does not bound the number of passes. Stop an
// unstable selector without publishing any part of the last pass.
// Charge every pass to the job, but limit changes per selector. A long
// acyclic chain can expose one previously unknown selector on each pass.
const MAX_EDGE_CHANGES = 16;
export function* execute(
  frame: GraphRevision,
  scope: RunScope,
  proof: ReadonlyMap<number, FormulaResult>,
  budget: GraphBudget,
  functions: ReadonlyMap<string, FunctionEntry> = DYNAMIC
): Generator<void, Evaluation> {
  const { index, inputs } = frame;
  const observed = new Map<number, readonly FormulaInput[]>();
  const verified = (id: number) => {
    if (scope.deferred?.has(id)) return false;
    const known = proof.get(id);
    return known !== undefined && known.kind !== 'unsupported' && !frame.dirty.has(id);
  };
  const counter = new RunCounter(resolveEngineLimits(scope.limits));
  let evaluations = 0;
  let checkpoint = 0;
  function evaluate(
    id: number,
    results?: ReadonlyMap<number, FormulaResult>,
    required?: ReadonlySet<number>
  ) {
    const binding = index.formula(id);
    const trace: FormulaInput[] = [];
    const observe = binding.selective
      ? (input: FormulaInput) => {
          budget.charge('graph-references', input.areas.length);
          trace.push(input);
        }
      : undefined;
    counter.step();
    evaluations++;
    const result = evaluateCell(
      inputs.source,
      binding,
      counter,
      scope.now,
      (ref) => {
        const other = index.at(ref);
        if (other === undefined) return undefined;
        const value = required?.has(other)
          ? results?.get(other)
          : verified(other)
            ? proof.get(other)
            : undefined;
        return value?.kind === 'unsupported' ? undefined : value;
      },
      {
        functions,
        observe,
        pending(ref) {
          const input = index.at(ref);
          return input !== undefined && !scope.deferred?.has(input) && !results?.has(input);
        },
      }
    );
    return { result, trace };
  }
  // Follow literal targets as the planner expands the requested set.
  // Never publish the values of these probes. A formula-valued selector
  // can acquire a different edge after computing its prerequisites.
  function discover(id: number) {
    const previous = observed.get(id);
    if (previous || !scope.targets || !index.formula(id).selective) return previous;
    const { trace } = evaluate(id);
    observed.set(id, trace);
    return trace;
  }
  const changes = new Map<number, number>();
  for (let pass = 1; ; pass++) {
    budget.check();
    const order = yield* schedule(frame, { ...scope, verified, reads: discover }, budget);
    const finalReads = new Map<number, readonly FormulaInput[]>();
    const results = new Map<number, FormulaResult>();
    let changed = false;
    for (const step of order.steps) {
      // A component has no internal ordering. Never feed an earlier
      // member's provisional result back into the same component.
      for (const id of step.members) {
        budget.step();
        const binding = index.formula(id);
        const cycle = step.kind === 'cycle';
        if (!cycle || binding.selective) {
          const { result, trace } = evaluate(id, results, order.required);
          // With `fullPrecision` off, the displayed value is the result (CT_CalcPr, 18.2.2).
          if (!cycle)
            results.set(
              id,
              inputs.displayed && result.kind !== 'unsupported'
                ? inputs.displayed(binding.ref, result)
                : result
            );
          if (binding.selective) {
            const last = observed.get(id) ?? binding.inputs;
            // Reading a longer prefix is progress. A new unresolved input
            // can stop even a single call before the next argument.
            if (!isPrefix(last, trace, budget)) {
              const count = (changes.get(id) ?? 0) + 1;
              if (count > MAX_EDGE_CHANGES) throw new GraphStopped('unstable-reads');
              changes.set(id, count);
              changed = true;
            } else if (last.length < trace.length) changed = true;
            observed.set(id, trace);
            finalReads.set(id, trace);
          }
        }
        if (cycle) results.set(id, unsupported('circular-reference'));
        const work = counter.steps + budget.visits;
        if (work - checkpoint >= 2048) {
          yield;
          budget.check();
          checkpoint = work;
        }
      }
    }
    if (!changed) {
      if (scope.deferred) yield* scope.deferred.finish(frame, finalReads, results, budget);
      budget.check();
      return {
        results,
        reads: finalReads,
        order,
        passes: pass,
        evaluations,
        steps: counter.steps,
        textUnits: counter.textUnits,
      };
    }
  }
}
