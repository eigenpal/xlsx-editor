/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The index belongs to one editable session. A build binds x:f to its
// x:c address (ECMA-376 Part 1, 18.3.1.40, CT_CellFormula and 18.3.1.4,
// CT_Cell, ST_CellRef 18.18.7). Worksheet identities come from the snapshot
// of x:sheet (CT_Sheet, 18.2.19). A structural change that can remap an
// identity invalidates the index. Nothing here opens or calculates a file.
import type { CellArea, CellRef, FormulaCell, SheetId } from '../formula-engine/source';
import { bindings, type Binding, type FormulaInputs } from './bindings';
import { GraphBudget, GraphStopped, type GraphLimits } from './budget';
import { FormulaPoints } from './formula-points';
import { ReaderSets, ReverseEdges } from './reverse-edges';
import { FormulaTemplates } from './templates';
import { TableReaders } from './request/tables';

type Visitor = (id: number) => void;
/** `today` and `now` are the volatile formulas that read the clock of a run. */
export type ClockTrait = 'today' | 'now';
type Trait =
  ClockTrait | 'anywhere' | 'volatile' | 'visibility' | 'format' | 'structure' | 'dataTable';
const TRAITS = [
  'volatile',
  'today',
  'now',
  'visibility',
  'format',
  'structure',
  'anywhere',
] as const;

const single = (ref: CellRef): CellArea => ({
  top: ref.row,
  left: ref.col,
  bottom: ref.row,
  right: ref.col,
});

/**
 * A formula keeps its id until removal. A patch never renumbers unrelated
 * formulas or copies their results. Operations that throw invalidate the
 * private index before the caller can publish a partial patch.
 */
export class DependencyIndex {
  readonly tableReaders = new TableReaders();
  readonly #positions = new FormulaPoints();
  readonly #formulas = new Map<number, Binding>();
  readonly #direct = new ReverseEdges();
  readonly #spans = new ReverseEdges();
  readonly #shared = new ReverseEdges();
  readonly #names = new Map<SheetId | null, ReaderSets<string>>();
  readonly #traits = new ReaderSets<Trait>();
  readonly #templates = new FormulaTemplates();
  readonly #order = new Map<SheetId, number>();
  #next = 0;
  #edges = 0;
  #units = 0;
  #usable = true;
  constructor(readonly limits: GraphLimits) {}

  register(sheet: SheetId) {
    if (this.#order.has(sheet)) throw new GraphStopped('invalid-source');
    this.#order.set(sheet, this.#order.size);
  }

  get size() {
    return this.#formulas.size;
  }
  get retained() {
    return { references: this.#edges, codeUnits: this.#units, templates: this.#templates.work() };
  }

  #check() {
    if (!this.#usable) throw new GraphStopped('invalid-source');
  }
  formula(id: number): Binding {
    this.#check();
    const f = this.#formulas.get(id);
    if (!f) throw new GraphStopped('invalid-source');
    return f;
  }
  at(ref: CellRef): number | undefined {
    this.#check();
    return this.#positions.get(ref);
  }
  *ids(budget: GraphBudget) {
    this.#check();
    for (const id of this.#formulas.keys()) {
      budget.step();
      yield id;
    }
  }
  forEach(budget: GraphBudget, accept: Visitor) {
    this.#check();
    for (const id of this.#formulas.keys()) {
      budget.step();
      accept(id);
    }
  }
  compare = (a: number, b: number): number => {
    const x = this.formula(a).ref,
      y = this.formula(b).ref;
    return this.#order.get(x.sheet)! - this.#order.get(y.sheet)! || x.row - y.row || x.col - y.col;
  };

  inArea(sheet: SheetId, area: CellArea, budget: GraphBudget, accept: Visitor) {
    this.#check();
    this.#positions.visit(sheet, area, budget.step, accept);
  }

  hasFormula(sheet: SheetId, area: CellArea, budget: GraphBudget): boolean {
    this.#check();
    return this.#positions.has(sheet, area, budget.step);
  }

  /**
   * Only actual formula points in a reference are ordering dependencies. A possible read of a
   * refused call is none. It could close a cycle that no evaluation of the formulas has.
   */
  prerequisites(id: number, budget: GraphBudget, accept: Visitor) {
    for (const input of this.formula(id).inputs) {
      if (input.possible || input.metadata) continue;
      for (const area of input.areas) this.inArea(input.sheet, area, budget, accept);
    }
  }

  /** Whether a reader has more than a possible read of this cell. */
  follows(id: number, { sheet, row, col }: CellRef, budget: GraphBudget): boolean {
    const { inputs } = this.formula(id);
    // The possible reads are always the last ones. Most formulas have none.
    if (!inputs[inputs.length - 1]?.possible) return true;
    for (const input of inputs) {
      budget.step();
      if (input.possible) return false;
      if (input.sheet !== sheet) continue;
      for (const { top, left, bottom, right } of input.areas) {
        budget.step();
        if (top <= row && row <= bottom && left <= col && col <= right) return true;
      }
    }
    return false;
  }

  /** Static readers and possible dynamic targets. Visit 'anywhere' once per batch. */
  readers(ref: CellRef, budget: GraphBudget, accept: Visitor) {
    this.#check();
    this.#direct.visit(ref, budget.step, accept);
    this.#spans.visit(ref, budget.step, accept);
  }
  sharedChildren(ref: CellRef, budget: GraphBudget, accept: Visitor) {
    this.#check();
    this.#shared.visit(ref, budget.step, accept);
  }
  nameUsers(scope: SheetId | null, key: string, budget: GraphBudget, accept: Visitor) {
    this.#check();
    budget.step();
    this.#names.get(scope)?.visit(key, budget.step, accept);
  }
  members(trait: Trait, budget: GraphBudget) {
    this.#check();
    return this.#traits.ids(trait, budget.step);
  }
  matching(trait: Trait, budget: GraphBudget, accept: Visitor) {
    this.#check();
    this.#traits.visit(trait, budget.step, accept);
  }

  // Release the prior batch before attaching any new reads. Two
  // selectors can exchange a large and a small range at the limit.
  // Never publish the index when a limit interrupted a replacement.
  *replaceReads(
    batch: ReadonlyMap<number, Binding['inputs']>,
    budget: GraphBudget
  ): Generator<void> {
    let done = false;
    let checkpoint = budget.visits;
    try {
      for (const id of batch.keys()) {
        this.#link(id, this.formula(id), false, budget);
        if (budget.visits - checkpoint >= 2048) {
          yield;
          budget.check();
          checkpoint = budget.visits;
        }
      }
      for (const [id, inputs] of batch) {
        const prior = this.formula(id);
        let edges = prior.edges - prior.spans.length - Number(prior.anywhere);
        for (const input of prior.inputs) edges -= input.areas.length;
        for (const input of inputs) edges += input.areas.length;
        if (edges > this.limits.references - this.#edges) throw new GraphStopped('references');
        const current: Binding = { ...prior, inputs, edges, spans: [], anywhere: false };
        this.#link(id, current, true, budget);
        this.#formulas.set(id, current);
        if (budget.visits - checkpoint >= 2048) {
          yield;
          budget.check();
          checkpoint = budget.visits;
        }
      }
      done = true;
    } finally {
      if (!done) this.#usable = false;
    }
  }

  /** Release every old binding before sizing a batch. Keep ids at surviving positions. */
  detach(at: CellRef, keepId: boolean, budget: GraphBudget) {
    this.#check();
    try {
      const old = this.at(at);
      if (old === undefined) return;
      this.#link(old, this.formula(old), false, budget);
      this.#formulas.delete(old);
      if (!keepId) this.#positions.delete(at, budget.step);
    } catch (error) {
      this.#usable = false;
      throw error;
    }
  }

  /** Bound once per source. Never keep a source or snapshot in the index. */
  editor(inputs: FormulaInputs, budget: GraphBudget) {
    this.#check();
    const bind = bindings(inputs, this.#templates, budget);
    return (at: CellRef, place: FormulaCell | null): number | undefined => {
      try {
        budget.check();
        const old = this.at(at);
        if (old !== undefined && this.#formulas.has(old)) this.detach(at, !!place, budget);
        if (!place) return;
        if (
          at.sheet !== place.sheet ||
          at.row !== place.row ||
          at.col !== place.col ||
          !this.#order.has(at.sheet)
        )
          throw new GraphStopped('invalid-source');
        if (this.size >= this.limits.formulas || !Number.isSafeInteger(this.#next))
          throw new GraphStopped('formulas');
        const id = old ?? this.#next++;
        const f = bind(place);
        if (f.edges > this.limits.references - this.#edges) throw new GraphStopped('references');
        if (f.units > this.limits.codeUnits - this.#units) throw new GraphStopped('codeUnits');
        this.#link(id, f, true, budget);
        this.#formulas.set(id, f);
        if (old === undefined) this.#positions.set(f.ref, id, budget.step);
        return id;
      } catch (error) {
        this.#usable = false;
        throw error;
      }
    };
  }

  #link(id: number, f: Binding, add: boolean, { step }: GraphBudget) {
    this.tableReaders.change(id, f, add);
    this.#edges += add ? f.edges : -f.edges;
    this.#units += add ? f.units : -f.units;
    for (const input of f.inputs)
      for (const area of input.areas) this.#direct.change(input.sheet, area, id, add, step);
    for (const { sheet, box } of f.spans) this.#spans.change(sheet, box, id, add, step);
    if (f.master) this.#shared.change(f.master.sheet, single(f.master), id, add, step);
    for (const { scope, key } of f.names) {
      step();
      let users = this.#names.get(scope);
      if (!users) {
        if (!add) continue;
        this.#names.set(scope, (users = new ReaderSets()));
      }
      users.change(key, id, add);
      if (users.empty) this.#names.delete(scope);
    }
    for (const kind of TRAITS) {
      if (f[kind]) this.#traits.change(kind, id, add);
    }
    if (f.type === 'dataTable') this.#traits.change('dataTable', id, add);
  }
}

/** Yield at bounded intervals so the worker can cancel a build before publication. */
export function* buildDependencies(
  inputs: FormulaInputs,
  sheets: Iterable<SheetId>,
  budget: GraphBudget
): Generator<void, DependencyIndex> {
  budget.check();
  const index = new DependencyIndex(budget.limits);
  let checkpoint = 0;
  for (const sheet of sheets) {
    budget.step();
    index.register(sheet);
    if (budget.visits - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = budget.visits;
    }
  }
  const edit = index.editor(inputs, budget);
  for (const place of inputs.source.formulaSteps?.() ?? inputs.source.formulas()) {
    budget.step();
    if (place) {
      if (index.at(place) !== undefined) throw new GraphStopped('invalid-source');
      edit(place, place);
    }
    const units = budget.visits + budget.codeUnits + budget.references;
    if (units - checkpoint >= 2048) {
      yield;
      budget.check();
      checkpoint = units;
    }
  }
  budget.check();
  return index;
}
