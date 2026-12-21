/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A revision and its verified prerequisites have one owner. Only a
// successful publication can make a result reusable across revisions.
import type { FormulaResult } from '../formula/formula-values';
import type { CellRef } from '../formula-engine/source';
import { GraphStopped, type GraphBudget } from './budget';
import type { GraphView, Released } from './committed-ops';
import type { FunctionEntry } from '../formula-engine/functions';
import { DYNAMIC } from './dynamic';
import { execute, type RunScope, type Evaluation } from './execute';
import { RevisionGraph, type GraphRevision } from './revision';

export interface Candidate extends Evaluation {
  readonly frame: GraphRevision;
  readonly excluded: ReadonlySet<number>;
  readonly deferred?: RunScope['deferred'];
  /** All publishable results, including untouched results from earlier runs. */
  entries(): Iterable<readonly [number, FormulaResult]>;
}

// A scoped refresh can change a volatile input while excluding a reader.
// Leave that reader dirty, even if it had a proof before the request.
function* omitted(frame: GraphRevision, evaluated: Evaluation, budget: GraphBudget) {
  const pending = new Set<number>();
  const excluded = new Set<number>();
  let checkpoint = budget.visits;
  for (const id of evaluated.results.keys()) {
    budget.step();
    if (frame.index.formula(id).volatile) pending.add(id);
    if (budget.visits - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = budget.visits;
    }
  }
  for (const id of pending) {
    budget.step();
    if (!evaluated.results.has(id)) excluded.add(id);
    frame.index.readers(frame.index.formula(id).ref, budget, (other) => pending.add(other));
    if (budget.visits - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = budget.visits;
    }
  }
  return excluded;
}
export class ConnectedCalculation {
  readonly #graph = new RevisionGraph();
  readonly #functions = new Map<string, FunctionEntry>(DYNAMIC);
  // Fixed for the lifetime of the graph. A new handler set needs a
  // fresh graph and cannot inherit any of these proofs.
  constructor(functions?: ReadonlyMap<string, FunctionEntry>) {
    if (functions)
      for (const [name, entry] of functions) this.#functions.set(name, Object.freeze({ ...entry }));
  }
  readonly #proof = new Map<number, FormulaResult>();
  #pending: Candidate | undefined;
  #busy = false;
  get current() {
    return this.#graph.current;
  }
  outcome(at: CellRef): FormulaResult | undefined {
    const frame = this.current;
    if (!frame || this.#busy) return;
    const id = frame.index.at(at);
    if (id === undefined || frame.dirty.has(id)) return;
    return this.#proof.get(id);
  }

  *synchronize(
    view: GraphView,
    changes: Iterable<Released>,
    budget: GraphBudget,
    rebuild = false
  ): Generator<void, GraphRevision> {
    if (this.#busy) throw new GraphStopped('invalid-source');
    this.#pending = undefined;
    this.#busy = true;
    const last = this.current;
    try {
      const frame = yield* this.#graph.synchronize(view, changes, budget, rebuild);
      if (frame !== last) {
        if (frame.route !== 'patch') this.#proof.clear();
        else for (const id of frame.retired) this.#proof.delete(id);
      }
      return frame;
    } finally {
      if (!this.current) this.#proof.clear();
      this.#busy = false;
    }
  }

  *prepare(frame: GraphRevision, scope: RunScope, budget: GraphBudget): Generator<void, Candidate> {
    if (this.#busy || frame !== this.current) throw new GraphStopped('invalid-source');
    this.#busy = true;
    this.#pending = undefined;
    try {
      const prior = this.#proof;
      const run = yield* execute(frame, scope, prior, budget, this.#functions);
      const excluded = yield* omitted(frame, run, budget);
      if (scope.deferred) {
        let checkpoint = budget.visits;
        for (const id of scope.deferred) {
          budget.step();
          excluded.add(id);
          if (budget.visits - checkpoint >= 2048) {
            yield;
            budget.check();
            checkpoint = budget.visits;
          }
        }
      }
      const self = this;
      const candidate: Candidate = {
        ...run,
        frame,
        excluded,
        deferred: scope.targets || scope.dirtySheet !== undefined ? undefined : scope.deferred,
        *entries() {
          const check = () => {
            if (self.#pending !== candidate) throw new GraphStopped('invalid-source');
          };
          check();
          for (const [id, value] of prior) {
            if (!run.results.has(id) && !excluded.has(id) && !frame.dirty.has(id)) {
              yield [id, value] as const;
              check();
            }
          }
          for (const entry of run.results) {
            yield entry;
            check();
          }
        },
      };
      budget.check();
      this.#pending = candidate;
      return candidate;
    } finally {
      this.#busy = false;
    }
  }

  cancel(candidate: Candidate) {
    if (this.#pending === candidate) this.#pending = undefined;
  }

  // This is the only mutating phase. A failed replacement must discard
  // the private index rather than let its next patch see half of a trace.
  // The host checks the writer lease and exact result identity in publish.
  *commit(
    candidate: Candidate,
    budget: GraphBudget,
    publish: () => boolean
  ): Generator<void, boolean> {
    const { frame } = candidate;
    if (this.#busy || candidate !== this.#pending || frame !== this.current) return false;
    this.#busy = true;
    let done = false;
    let touched = false;
    try {
      budget.check();
      touched = candidate.reads.size > 0;
      for (const step of frame.index.replaceReads(candidate.reads, budget)) {
        yield step;
        if (this.#pending !== candidate) return false;
      }
      // Keep results private until the last yield and lease check. A
      // stopped transfer discards the frame and cannot leak a partial proof.
      let transferred = 0;
      for (const id of candidate.excluded) {
        budget.step();
        touched = true;
        this.#graph.defer(frame, [id]);
        if (++transferred % 2048 === 0) {
          yield;
          if (this.#pending !== candidate) return false;
        }
      }
      for (const [id, result] of candidate.results) {
        budget.step();
        touched = true;
        this.#graph.acknowledge(frame, [id]);
        this.#proof.set(id, result);
        if (++transferred % 2048 === 0) {
          yield;
          if (this.#pending !== candidate) return false;
        }
      }
      budget.check();
      if (this.#pending !== candidate || !publish()) return false;
      frame.index.tableReaders.confirm(frame.revision, candidate.deferred);
      done = true;
      return true;
    } finally {
      if (!done && touched) {
        this.#graph.discard(frame);
        this.#proof.clear();
      }
      this.#pending = undefined;
      this.#busy = false;
    }
  }
}
