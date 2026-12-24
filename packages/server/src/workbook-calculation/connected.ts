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
import type { ClockTrait } from './dependency-index';
import { DYNAMIC } from './dynamic';
import { execute, type RunScope, type Evaluation } from './execute';
import { RevisionGraph, type GraphRevision } from './revision';
import type { Tried } from './work-allowance';

/** The serial date-time of a run, or undefined when the workbook cannot represent it. */
type Clock = { readonly now: number | undefined };

export interface Candidate extends Evaluation {
  readonly frame: GraphRevision;
  readonly excluded: ReadonlySet<number>;
  /** The results that belong to an earlier time. This run did not calculate them again. */
  readonly expired: Set<number>;
  readonly clock: Clock;
  readonly deferred?: RunScope['deferred'];
  /** All publishable results, including untouched results from earlier runs. */
  entries(): Iterable<readonly [number, FormulaResult]>;
}

// A scoped refresh can change a volatile input while excluding a reader.
// Leave that reader dirty, even if it had a proof before the request. The
// same applies to the readers of a formula that has its first result now.
function* omitted(
  frame: GraphRevision,
  evaluated: Evaluation,
  budget: GraphBudget,
  prior: ReadonlyMap<number, FormulaResult> | undefined
) {
  const pending = new Set<number>();
  const excluded = new Set<number>();
  let checkpoint = budget.visits;
  for (const [id, result] of evaluated.results) {
    budget.step();
    if (
      frame.index.formula(id).volatile ||
      (result.kind !== 'unsupported' && prior?.get(id)?.kind === 'unsupported')
    )
      pending.add(id);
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

/** The functions that give another value at the time `b` than at the time `a`. */
function expiring(a: Clock, b: Clock): readonly ClockTrait[] {
  if (Object.is(a.now, b.now)) return [];
  const day = ({ now }: Clock) => Math.floor(now ?? Number.NaN);
  return Object.is(day(a), day(b)) ? ['now'] : ['today', 'now'];
}

// One publication never mixes the results of two times. NOW and TODAY (ECMA-376 Part 1,
// 18.17.7.234 and 18.17.7.326) are the only functions that read the clock. A partial request at
// another time can omit such a formula or a reader of it, also when it calculates no volatile
// formula itself. Withdraw these results until a later run calculates them. The formulas do not
// become dirty: no input changed, and a dirty formula would take the turn of a refused one.
// A result with a refusal claims no value, so it keeps its reason.
function* withdrawn(
  { index, dirty }: GraphRevision,
  { results }: Evaluation,
  excluded: ReadonlySet<number>,
  prior: ReadonlyMap<number, FormulaResult>,
  earlier: ReadonlySet<number>,
  traits: readonly ClockTrait[],
  budget: GraphBudget
) {
  const expired = new Set<number>();
  const readers = new Set<number>();
  let checkpoint = budget.visits;
  function* pause() {
    budget.step();
    if (budget.visits - checkpoint < 2048) return;
    yield;
    budget.check();
    checkpoint = budget.visits;
  }
  const hold = (id: number) => {
    if (!results.has(id) && !excluded.has(id) && !dirty.has(id)) expired.add(id);
  };
  for (const id of earlier) {
    hold(id);
    yield* pause();
  }
  for (const trait of traits)
    for (const id of index.members(trait, budget)) {
      readers.add(id);
      yield* pause();
    }
  for (const id of readers) {
    const known = prior.get(id);
    if (known && known.kind !== 'unsupported') hold(id);
    index.readers(index.formula(id).ref, budget, (reader) => readers.add(reader));
    yield* pause();
  }
  return expired;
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
  /** The formulas that a work limit refused, and the record of each one. */
  readonly #limited = new Map<number, Tried>();
  /** Whether the volatile formulas go before the refused ones in the next run. */
  #owed = false;
  /** The proofs that belong to an earlier time than the last run. No reader can see them. */
  #expired = new Set<number>();
  /** The time of each other proof that depends on the clock. */
  #clock: Clock | undefined;
  #pending: Candidate | undefined;
  #busy = false;
  get current() {
    return this.#graph.current;
  }
  /** Whether an explicit request can try a refused formula again. */
  get unfinished() {
    return this.#limited.size > 0;
  }
  #forget() {
    this.#proof.clear();
    this.#limited.clear();
    this.#owed = false;
    this.#expired.clear();
    this.#clock = undefined;
  }
  outcome(at: CellRef): FormulaResult | undefined {
    const frame = this.current;
    if (!frame || this.#busy) return;
    const id = frame.index.at(at);
    if (id === undefined || frame.dirty.has(id) || this.#expired.has(id)) return;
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
    // Every explicit rebuild installs a fresh frame. The old one has no
    // role in the identity check below and can be released during the scan.
    const last = rebuild ? undefined : this.current;
    try {
      const frame = yield* this.#graph.synchronize(view, changes, budget, rebuild);
      if (frame !== last) {
        if (frame.route !== 'patch') this.#forget();
        else
          for (const id of frame.retired) {
            this.#proof.delete(id);
            this.#limited.delete(id);
            this.#expired.delete(id);
          }
      }
      return frame;
    } finally {
      if (!this.current) this.#forget();
      this.#busy = false;
    }
  }

  *prepare(frame: GraphRevision, scope: RunScope, budget: GraphBudget): Generator<void, Candidate> {
    if (this.#busy || frame !== this.current) throw new GraphStopped('invalid-source');
    this.#busy = true;
    this.#pending = undefined;
    try {
      const prior = this.#proof;
      const run = yield* execute(
        frame,
        scope,
        prior,
        budget,
        this.#functions,
        this.#limited,
        this.#owed
      );
      const partial = scope.targets !== undefined || scope.dirtySheet !== undefined;
      const excluded = yield* omitted(frame, run, budget, partial ? prior : undefined);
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
      const clock: Clock = { now: scope.now };
      const expired = yield* withdrawn(
        frame,
        run,
        excluded,
        prior,
        this.#expired,
        partial && this.#clock ? expiring(this.#clock, clock) : [],
        budget
      );
      const self = this;
      const candidate: Candidate = {
        ...run,
        frame,
        excluded,
        expired,
        clock,
        deferred: scope.targets || scope.dirtySheet !== undefined ? undefined : scope.deferred,
        *entries() {
          const check = () => {
            if (self.#pending !== candidate) throw new GraphStopped('invalid-source');
          };
          check();
          for (const [id, value] of prior) {
            if (
              !run.results.has(id) &&
              !excluded.has(id) &&
              !expired.has(id) &&
              !frame.dirty.has(id)
            ) {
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
        // Read this before the formula loses its dirty state. A total that reads another refused
        // one names that input. Keep its record, so no later run repeats work that cannot fit.
        if (
          result.kind === 'unsupported' &&
          (result.reason === 'work-limit' ||
            (result.reason === 'input-not-calculated' && candidate.refused(id)))
        )
          this.#limited.set(id, candidate.tried(id));
        else this.#limited.delete(id);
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
      this.#owed = candidate.owed;
      this.#expired = candidate.expired;
      this.#clock = candidate.clock;
      done = true;
      return true;
    } finally {
      if (!done && touched) {
        this.#graph.discard(frame);
        this.#forget();
      }
      this.#pending = undefined;
      this.#busy = false;
    }
  }
}
