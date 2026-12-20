/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// ST_CalcMode autoNoTable (18.18.4) concerns x:f/@t="dataTable"
// (CT_CellFormula, 18.3.1.40, ST_CellFormulaType, 18.18.6).
// A worksheet table and its calculated columns are ordinary inputs.
// A table master can own unmaterialized output cells: readers of these
// coordinates have to wait too. Never enumerate the output rectangle.
import type { FormulaInput } from '../../formula-engine/graph';
import type { FormulaResult } from '../../formula/formula-values';
import { snapshotState } from '../../workbook-source/snapshot';
import { GraphStopped, type GraphBudget } from '../budget';
import { ChangedAreas, ReverseEdges } from '../reverse-edges';
import type { Binding } from '../bindings';
import type { GraphRevision } from '../revision';

function* metered<T>(task: Generator<undefined, T>, budget: GraphBudget): Generator<void, T> {
  let checkpoint = budget.visits;
  for (;;) {
    const step = task.next();
    if (step.done) return step.value;
    budget.step();
    if (budget.visits - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = budget.visits;
    }
  }
}

function* touches(outputs: ChangedAreas, b: Binding) {
  if (b.type === 'dataTable' || b.anywhere) return true;
  for (const input of b.inputs) {
    for (const area of input.areas) {
      yield undefined;
      if (yield* outputs.intersects(input.sheet, area)) return true;
    }
  }
  for (const { sheet, box } of b.spans) {
    yield undefined;
    if (yield* outputs.intersects(sheet, box)) return true;
  }
  return false;
}

interface CachedReaders {
  readonly outputs: ChangedAreas;
  readonly direct: Set<number>;
  readonly pending: Set<number>;
}

// The graph owns this cache. Hold no snapshots here. Build the first
// time a table can block an automatic request. Edits to ordinary values
// leave it intact. Only replaced bindings need an intersection check.
export class TableReaders {
  #cache: CachedReaders | undefined;
  #version = 0;
  #saved?: { revision: number; held: ReadonlySet<number> };

  // Only a published, complete selection proves which conditional readers
  // wait on this revision. A volatile selector needs a fresh trace.
  confirm(revision: number, deferred?: DeferredTables) {
    this.#version++;
    this.#saved = deferred?.reusable ? { revision, held: deferred } : undefined;
  }
  change(id: number, formula: Binding, add: boolean) {
    this.#version++;
    this.#saved = undefined;
    if (!this.#cache) return;
    if (formula.type === 'dataTable') {
      this.#cache = undefined;
      return;
    }
    if (add) this.#cache.pending.add(id);
    else {
      this.#cache.direct.delete(id);
      this.#cache.pending.delete(id);
    }
  }
  *#build(
    { index, snapshot }: GraphRevision,
    budget: GraphBudget
  ): Generator<undefined, CachedReaders | undefined> {
    const masters = index.members('dataTable', budget);
    const first = masters.next();
    if (first.done) return;
    const state = snapshotState(snapshot);
    if (!state) throw new GraphStopped('invalid-source');
    const ordinals = new Map<string, number>();
    for (const sheet of snapshot.sheets) {
      yield undefined;
      ordinals.set(sheet.id, sheet.ordinal);
    }
    const outputs = new ChangedAreas();
    for (let c: IteratorResult<number> = first; !c.done; c = masters.next()) {
      yield undefined;
      const { sheet, row, col } = index.formula(c.value).ref;
      const before = state.blockVisits.visits;
      const area = state.blocks
        .get(ordinals.get(sheet)!)
        ?.at(row, col, (b) => b.row === row && b.col === col);
      for (let i = before; i < state.blockVisits.visits; i++) budget.step();
      if (!area) throw new GraphStopped('invalid-source');
      outputs.put(sheet, area, budget.step);
    }
    const direct = new Set<number>();
    for (const id of index.ids(budget)) {
      yield undefined;
      if (yield* touches(outputs, index.formula(id))) direct.add(id);
    }
    return { outputs, direct, pending: new Set() };
  }
  *read(frame: GraphRevision, budget: GraphBudget) {
    const version = this.#version;
    const job = metered(this.#select(frame, budget), budget);
    for (;;) {
      if (version !== this.#version) throw new GraphStopped('invalid-source');
      const step = job.next();
      if (step.done) return step.value;
      yield;
    }
  }
  *#select(
    frame: GraphRevision,
    budget: GraphBudget
  ): Generator<undefined, DeferredTables | undefined> {
    const { index } = frame;
    const cache = this.#cache ?? (yield* this.#build(frame, budget));
    if (!cache) return;
    this.#cache = cache;
    for (const id of cache.pending) {
      yield undefined;
      if (yield* touches(cache.outputs, index.formula(id))) cache.direct.add(id);
      cache.pending.delete(id);
    }
    const volatile = new Set<number>();
    for (const id of index.members('volatile', budget)) {
      yield undefined;
      volatile.add(id);
    }
    for (const id of volatile) {
      yield undefined;
      index.readers(index.formula(id).ref, budget, (other) => volatile.add(other));
    }
    const excluded = new DeferredTables(cache.outputs, cache.direct, !volatile.size);
    if (this.#saved?.revision === frame.revision) {
      for (const id of this.#saved.held) {
        yield undefined;
        excluded.add(id);
      }
      return excluded;
    }
    // A changed conditional expression might no longer consume an output.
    // Let it choose the branch first, then test its actual reads.
    const retain = (id: number) => {
      const formula = index.formula(id);
      if (
        formula.type === 'dataTable' ||
        !formula.selective ||
        !(frame.dirty.has(id) || volatile.has(id))
      )
        excluded.add(id);
    };
    for (const id of cache.direct) {
      yield undefined;
      retain(id);
    }
    for (const id of excluded) {
      yield undefined;
      index.readers(index.formula(id).ref, budget, retain);
    }
    return excluded;
  }
}

// A newly selected IF branch can read an implicit output that was not
// part of the last trace. Propagate this through both new and retained
// readers before a candidate becomes visible. Discard these tentative
// outcomes and leave the omitted cells dirty for an explicit request.
export class DeferredTables extends Set<number> {
  constructor(
    private readonly outputs: ChangedAreas,
    private readonly direct: ReadonlySet<number>,
    readonly reusable: boolean
  ) {
    super();
  }
  *#extend(
    frame: GraphRevision,
    reads: Map<number, readonly FormulaInput[]>,
    results: Map<number, FormulaResult>,
    budget: GraphBudget
  ): Generator<undefined, void> {
    for (const id of this.direct) {
      yield undefined;
      if (!reads.has(id)) this.add(id);
    }
    const tentative = new ReverseEdges();
    for (const [id, inputs] of reads) {
      yield undefined;
      for (const input of inputs) {
        for (const area of input.areas) {
          yield undefined;
          if (yield* this.outputs.intersects(input.sheet, area)) this.add(id);
          else tentative.change(input.sheet, area, id, true, budget.step);
        }
      }
    }
    for (const id of this) {
      yield undefined;
      const ref = frame.index.formula(id).ref;
      tentative.visit(ref, budget.step, (other) => this.add(other));
      frame.index.readers(ref, budget, (other) => {
        if (!reads.has(other)) this.add(other);
      });
    }
    for (const id of this) {
      yield undefined;
      results.delete(id);
      reads.delete(id);
    }
  }
  *finish(
    frame: GraphRevision,
    reads: Map<number, readonly FormulaInput[]>,
    results: Map<number, FormulaResult>,
    budget: GraphBudget
  ) {
    yield* metered(this.#extend(frame, reads, results, budget), budget);
  }
}

export function* excludeDataTables(frame: GraphRevision, budget: GraphBudget) {
  return yield* frame.index.tableReaders.read(frame, budget);
}
