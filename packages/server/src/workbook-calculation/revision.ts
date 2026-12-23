/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The writer releases immutable snapshots after a commit. Retire a job before
// changing the index it reads. Neither a failed update nor a revision gap can
// preserve a proof. Formula positions are x:c and x:f (CT_Cell, CT_CellFormula,
// ECMA-376 Part 1, 18.3.1.4 and 18.3.1.40). A shared child's text depends on
// its master even when the child does not reference the master's value.
import { MAX_COLS, cellHasFormula, cellKey, type SheetIndex } from '@xlsx-editor.dev/core/store';
import type { CellRef, FormulaCell } from '../formula-engine/source';
import { sheetIndexOf, snapshotState, type WorkbookSnapshot } from '../workbook-source/snapshot';
import { revisionInputs, type FormulaInputs } from './bindings';
import { GraphStopped, type GraphBudget } from './budget';
import { effects, location, type GraphView, type Released, type Touched } from './committed-ops';
import { DisplayReader } from './displayed-facts';
import { ChangedAreas } from './reverse-edges';
import { buildDependencies, type DependencyIndex } from './dependency-index';

export interface GraphRevision {
  readonly revision: number;
  readonly snapshot: WorkbookSnapshot;
  readonly inputs: FormulaInputs;
  readonly index: DependencyIndex;
  readonly dirty: ReadonlySet<number>;
  /** Changed formula identities, not the number of input or result cells. */
  readonly invalidated: ReadonlySet<number>;
  readonly removed: readonly CellRef[];
  readonly retired: readonly number[];
  readonly route: 'cold' | 'rebuild' | 'patch';
}

interface Replacement {
  readonly at: CellRef;
  readonly before: number | undefined;
  readonly place: FormulaCell | null;
}

/** Never infer membership in a shared group from an old cell or a saved value. */
function formulaAt(sheet: SheetIndex, key: number): boolean {
  const c = sheet.cells.get(key);
  return !!c && cellHasFormula(c.el);
}

function* patch(
  previous: GraphRevision,
  current: WorkbookSnapshot,
  revision: number,
  inputs: FormulaInputs,
  changed: Touched,
  budget: GraphBudget,
  dirty: Set<number>
): Generator<undefined, GraphRevision | null> {
  const index = previous.index;
  const before = snapshotState(previous.snapshot)!;
  const after = snapshotState(current)!;
  const refs: CellRef[] = [];
  const edits: Replacement[] = [];
  const removed: CellRef[] = [];
  const retired: number[] = [];
  const affected = new Set<number>();
  const add = (id: number) => {
    affected.add(id);
  };
  // CELL and SUBTOTAL depend on different aspects of their references
  // (ECMA-376 Part 1, 18.17.7.34 and 18.17.7.305). No cell in a span is
  // materialized for a format or visibility change.
  function* markMetadata(
    kind: 'visibility' | 'format',
    areas: typeof changed.formats,
    all = false
  ): Generator<undefined> {
    if (!all && !areas.length) return;
    const metadata = new ChangedAreas();
    if (!all)
      for (const area of areas) {
        yield undefined;
        metadata.put(area.sheet, area, budget.step);
      }
    for (const id of index.members(kind, budget)) {
      yield undefined;
      const f = index.formula(id);
      if (all || !f.inputs.length || f.anywhere || f.spans.length) {
        add(id);
        continue;
      }
      for (const input of f.inputs) {
        if (affected.has(id)) break;
        yield undefined;
        for (const box of input.areas) {
          yield undefined;
          if (yield* metadata.intersects(input.sheet, box)) {
            add(id);
            break;
          }
        }
      }
    }
  }
  if (changed.structure) {
    index.matching('structure', budget, add);
    index.matching('anywhere', budget, add);
  }
  yield* markMetadata('visibility', changed.visibility);
  yield* markMetadata('format', changed.formats, changed.stylesRestored);
  if (changed.visibility.length || changed.formats.length || changed.stylesRestored)
    index.matching('anywhere', budget, add);
  for (const { ordinal, sheet, keys, restored } of changed.sheets.values()) {
    const prior = sheetIndexOf(before, ordinal)!;
    const next = sheetIndexOf(after, ordinal)!;
    // A restore can put a different cell into any column in the row. Every
    // formula in that row loses its proof, even an unchanged expression.
    for (const row of restored) {
      yield undefined;
      index.inArea(sheet, { top: row, bottom: row, left: 0, right: MAX_COLS - 1 }, budget, add);
    }
    for (const key of keys) {
      yield undefined;
      const at = location(sheet, key);
      const old = index.at(at);
      if (prior.cells.get(key)?.el === next.cells.get(key)?.el && old === undefined) continue;
      refs.push(at);
      index.readers(at, budget, add);
      if (!formulaAt(prior, key) && !formulaAt(next, key)) continue;
      // A report, ambiguity or missing shared master can change which
      // positions exist. A fresh enumeration owns that decision.
      if (old === undefined && formulaAt(prior, key)) return null;
      if (old !== undefined) {
        add(old);
        index.sharedChildren(at, budget, (id) => {
          const member = index.formula(id).ref;
          keys.add(cellKey(member.row, member.col));
        });
      }
      let place: FormulaCell | null = null;
      if (formulaAt(next, key)) {
        place = { ...at, available: true };
        // Test the owner without translating a shared child. Binding
        // charges the complete move before it first reads the formula.
        if (inputs.allowed && !inputs.allowed(place)) return null;
      }
      edits.push({ at, before: old, place });
    }
  }
  // Old dependencies must be known before any replacement removes an edge.
  // The old bindings must leave together. Swapping a short formula
  // and a long one cannot need more retained space in one edit order.
  for (const edit of edits) {
    yield undefined;
    if (edit.before === undefined) continue;
    index.detach(edit.at, !!edit.place, budget);
    if (!edit.place) {
      affected.delete(edit.before);
      dirty.delete(edit.before);
      removed.push(edit.at);
      retired.push(edit.before);
    }
  }
  const update = index.editor(inputs, budget);
  for (const edit of edits) {
    if (!edit.place) continue;
    yield undefined;
    add(update(edit.at, edit.place)!);
  }
  if (edits.length)
    for (const at of refs) {
      yield undefined;
      index.readers(at, budget, add);
    }
  if (refs.length) index.matching('anywhere', budget, add);
  // Set iteration appends discoveries in insertion order, including cycles.
  // Keep the new wave distinct from outstanding work on earlier revisions.
  for (const id of affected) {
    yield undefined;
    dirty.add(id);
    index.readers(index.formula(id).ref, budget, add);
  }
  return {
    revision,
    snapshot: current,
    inputs,
    index,
    dirty,
    invalidated: affected,
    removed,
    retired,
    route: 'patch',
  };
}

/** Run a private read in bounded slices. Budgets include skipped keys and range probes. */
function* scan<T>(
  steps: Generator<undefined, T>,
  budget: GraphBudget,
  slice: { start: number }
): Generator<void, T> {
  for (;;) {
    const step = steps.next();
    if (step.done) return step.value;
    budget.step();
    const total = budget.visits + budget.codeUnits + budget.references;
    if (total - slice.start >= 2048) {
      yield;
      budget.check();
      slice.start = total;
    }
  }
}

/** One owner per writer. A published result layer outlives the mutable index independently. */
export class RevisionGraph {
  #ready: GraphRevision | undefined;
  #busy = false;
  #dirty = new Set<number>();
  readonly #display = new DisplayReader();
  get current() {
    return this.#ready;
  }

  /** Only a successful publication removes work. Old jobs cannot acknowledge a newer edit. */
  discard(frame: GraphRevision) {
    if (frame === this.#ready) {
      this.#ready = undefined;
      this.#dirty.clear();
    }
  }
  defer(frame: GraphRevision, ids: Iterable<number>) {
    if (frame !== this.#ready) return false;
    for (const id of ids) this.#dirty.add(id);
    return true;
  }
  acknowledge(frame: GraphRevision, verified: Iterable<number>) {
    if (frame !== this.#ready) return false;
    for (const id of verified) this.#dirty.delete(id);
    return true;
  }
  *synchronize(
    view: GraphView,
    changes: Iterable<Released>,
    budget: GraphBudget,
    rebuild = false
  ): Generator<void, GraphRevision> {
    if (this.#busy) throw new GraphStopped('invalid-source');
    const previous = this.#ready;
    const snapshot = view.snapshot;
    budget.check();
    if (
      !snapshot ||
      snapshot.revision !== view.storeRevision ||
      !Number.isSafeInteger(view.revision) ||
      view.revision < 1 ||
      (previous && view.revision < previous.revision)
    )
      throw new GraphStopped('invalid-source');
    if (
      !rebuild &&
      previous &&
      previous.revision === view.revision &&
      snapshot === previous.snapshot
    )
      return previous;
    this.#ready = undefined;
    this.#busy = true;
    try {
      let inputs: FormulaInputs | undefined;
      let result: GraphRevision | null = null;
      const slice = { start: budget.visits + budget.codeUnits + budget.references };
      const read = () => scan(revisionInputs(snapshot, this.#display), budget, slice);
      if (previous && !rebuild) {
        const changed = yield* scan(
          effects(
            previous.snapshot,
            previous.revision,
            snapshot,
            view.revision,
            changes,
            budget,
            previous.index,
            view.owner
          ),
          budget,
          slice
        );
        if (changed) {
          inputs = yield* read();
          result = yield* scan(
            patch(previous, snapshot, view.revision, inputs, changed, budget, this.#dirty),
            budget,
            slice
          );
        }
      }
      if (!result) {
        inputs ??= yield* read();
        const index = yield* buildDependencies(
          inputs,
          snapshot.sheets.map((s) => s.id),
          budget
        );
        const dirty = new Set<number>();
        index.forEach(budget, (id) => dirty.add(id));
        this.#dirty = dirty;
        result = {
          revision: view.revision,
          snapshot,
          inputs,
          index,
          dirty,
          invalidated: new Set(dirty),
          removed: [],
          retired: [],
          route: previous || rebuild ? 'rebuild' : 'cold',
        };
      }
      budget.check();
      this.#ready = result;
      return result;
    } finally {
      if (!this.#ready) this.#dirty.clear();
      this.#busy = false;
    }
  }
}
