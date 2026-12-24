/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Calculate unrelated formulas before a large call and its readers. The order of the
// dependencies stays the same inside each stage (x:f, CT_CellFormula, ECMA-376 Part 1,
// 18.3.1.40). A stage changes only when a formula runs, never what it can read.
//
// The function table reports the first large call of a formula, so a workbook without one
// visits no edge here. That formula and all its readers then wait for the rest of this run.
// The reader edges come from the graph, and the graph budget counts each visit. A read that
// has no edge yet, such as a new dynamic target, also makes its formula wait. It can never use
// a missing result as a refusal.
//
// The small formulas must know all their reads before a large call uses the rest of the run. So
// a pass ends after its first stage when one of them read an input too early.
import type { FormulaResult } from '../formula/formula-values';
import type { EngineLimits } from '../formula-engine/engine-limits';
import type { GraphBudget } from './budget';
import { isMeasured } from './measured-calls';
import type { CalculationOrder, CalculationStep } from './order';
import type { GraphRevision } from './revision';
import {
  cellsOf,
  UNTRIED,
  WorkMeter,
  type FinishedCalls,
  type Level,
  type Stage,
  type Tried,
} from './work-allowance';

const STAGES: readonly Stage[] = [
  'early',
  'measured',
  'late',
  'refused',
  'last',
  'yielded',
  'yielded-last',
];

export class LateWork {
  /** The stage of each formula that waits: its own large call, or the last one of its inputs. */
  readonly #waiting = new Map<number, Level>();
  /** The formulas that met a large call themselves. */
  readonly #large = new Map<number, Level>();
  /** The record of each formula that this run refused. */
  readonly #tried = new Map<number, Tried>();
  /** The calls that a waiting formula finished in this pass. */
  readonly #finished = new Map<number, FinishedCalls>();
  readonly #unread: number[] = [];
  readonly #meters: WorkMeter[] = [];
  /** The current stage. Outside the stages, no formula waits. */
  #level = STAGES.length;
  #postponed = false;
  /** The volatile formulas that this run started after its small ones. */
  readonly #started = new Set<number>();
  /** A large volatile formula lets the refused ones go first in this run. */
  #gave = false;
  #later = false;
  /** The formulas whose inputs can change without an edit, or undefined for any formula. */
  #volatile: ReadonlySet<number> | undefined;
  /** The refused formulas that this pass tries, and that can keep a result until an edit. */
  #lasting: ReadonlySet<number> = new Set();
  /** The last pass ended after its small formulas, so another pass must follow. */
  cut = false;

  constructor(
    private readonly frame: Pick<GraphRevision, 'index' | 'dirty'>,
    private readonly budget: GraphBudget,
    /** False for an explicit step limit, which applies to every call alike. */
    readonly enabled: boolean,
    /** The formulas that an earlier run refused, with their records. */
    private readonly limited: ReadonlyMap<number, Tried> = new Map(),
    /** The volatile formulas go first, because the last run left them without a result. */
    private readonly owed = false
  ) {}

  meter(limits: EngineLimits): WorkMeter {
    const meter = new WorkMeter(limits);
    if (this.enabled) meter.stage = 'early';
    meter.later = this.#later;
    this.#meters.push(meter);
    return meter;
  }

  /** Take the order of the next pass. It can change an input, so no finished call stays. */
  plan({ volatile, lasting }: CalculationOrder): void {
    this.#finished.clear();
    this.#volatile = volatile;
    this.#lasting = lasting;
  }
  /**
   * Whether a large call of this formula waits for the formulas that have the turn. A volatile
   * input starts a formula again in each run, with or without a result (x:f, CT_CellFormula and
   * its `ca`, ECMA-376 Part 1, 18.3.1.40). So it must not take the same steps in each run from
   * the refused formulas that can keep their results. Those have the first turn. Two volatile
   * formulas could else take turns, and leave no turn for the others. When such a turn gave no
   * result, the volatile formulas have the next one, and the refused ones use the rest.
   */
  yields(id: number): boolean {
    if (!this.#lasting.size || this.#tried.has(id)) return false;
    const lasting = this.#lasting.has(id);
    if (this.owed) return lasting;
    return !lasting && !!this.#volatile?.has(id) && !this.frame.dirty.has(id);
  }
  /** Note a formula that the caller starts. */
  start(id: number): void {
    if (this.enabled && this.#level && this.#changes(id)) this.#started.add(id);
  }
  /** Whether a large volatile formula waits for this one, which has the turn. */
  whole(id: number): boolean {
    return this.#gave && this.#lasting.has(id);
  }
  /**
   * Whether the volatile formulas go first in the next run. They do when this run left a large
   * one without a result, and no refused formula got a result for it. So many formulas that can
   * never fit take at most every second run from them. The next run always gives the turn back,
   * so a volatile formula that can never fit does not keep it. A run without refused formulas
   * has no turn. It counts only when a volatile formula lost the result that it had.
   */
  owes(
    results: ReadonlyMap<number, FormulaResult>,
    proof: ReadonlyMap<number, FormulaResult>
  ): boolean {
    const has = (id: number, from = results) => {
      this.budget.step();
      return from.has(id) && from.get(id)!.kind !== 'unsupported';
    };
    // A request for other cells takes no turn.
    if (!this.#started.size) return this.owed;
    let lost = false;
    let had = false;
    for (const id of this.#started) {
      if (has(id) || !this.#tried.has(id)) continue;
      lost = true;
      had ||= !this.frame.dirty.has(id) && has(id, proof);
    }
    if (!lost || (this.owed && this.#lasting.size)) return false;
    if (!this.#lasting.size) return had;
    for (const id of this.#lasting) if (has(id)) return false;
    return true;
  }

  /** A formula that already met a large call. Discovery uses its known edges. */
  large(id: number): boolean {
    return this.#large.has(id);
  }
  /** The stage that a reader of this formula must wait for, or 0 when it can read it now. */
  holds(id: number): Level | 0 {
    if (!this.#waiting.size) return 0;
    const level = this.#waiting.get(id) ?? 0;
    return level > this.#level ? level : 0;
  }
  /** Whether the inputs of a formula can change without an edit. */
  #changes(id: number): boolean {
    return this.#volatile?.has(id) ?? this.frame.index.formula(id).volatile;
  }
  /** The record of a refused formula. An edit or a volatile input can change its work. */
  tried(id: number): Tried {
    const known = this.#tried.get(id) ?? this.limited.get(id);
    if (!known) return UNTRIED;
    const changed =
      this.#changes(id) || (!this.#tried.has(id) && (!this.#volatile || this.frame.dirty.has(id)));
    return changed ? { few: 0, most: known.most } : known;
  }
  /** Whether this run refused the formula at least once. */
  refused(id: number): boolean {
    return this.#tried.has(id);
  }
  refuse(id: number, steps: number): void {
    const { few, most } = this.tried(id);
    this.#tried.set(id, { few: Math.max(few, steps), most: Math.max(most, steps) });
  }

  /**
   * Whether a formula must wait before it uses a step, because its known ranges are larger than
   * the room of the early stage. The graph budget counts the scan of its reads and its tree.
   * A formula that an earlier run refused always waits, so it can never stop this run.
   */
  defers(id: number, meter: WorkMeter): boolean {
    if (this.#level !== 0) return false;
    if (this.limited.has(id)) return true;
    if (!meter.crowded) return false;
    const { inputs, tree } = this.frame.index.formula(id);
    let cells = 0;
    for (const input of inputs) {
      this.budget.step();
      cells += cellsOf(input);
    }
    if (cells <= meter.room) return false;
    for (const node of tree?.nodes ?? []) {
      this.budget.step();
      if (node.kind === 'call' && isMeasured(node.name)) return true;
    }
    return false;
  }

  /** The calls that a formula finished in this pass before it had to wait. */
  finished(id: number): FinishedCalls | undefined {
    return this.#finished.get(id);
  }
  postpone(id: number, level: Level, finished?: FinishedCalls): void {
    this.#postponed = true;
    if (finished) this.#finished.set(id, finished);
    else this.#finished.delete(id);
    if (level >= 5 && !this.owed && this.yields(id)) this.#gave = true;
    if ((this.#large.get(id) ?? 0) < level) this.#large.set(id, level);
    this.#wait(id, level);
  }
  #wait(id: number, level: Level): void {
    if ((this.#waiting.get(id) ?? 0) >= level) return;
    this.#waiting.set(id, level);
    this.#unread.push(id);
  }

  /** Follow each reader once for each stage that it waits for, in bounded slices. */
  *spread(): Generator<void> {
    const { budget } = this;
    const { index } = this.frame;
    let checkpoint = budget.visits;
    while (this.#unread.length) {
      const id = this.#unread.pop()!;
      const level = this.#waiting.get(id)!;
      budget.step();
      const { ref } = index.formula(id);
      index.readers(ref, budget, (reader) => {
        // A refused call can have stopped before a range that it never reads. Do not let it wait
        // for a formula that yields to it. If it does read that formula, it waits then.
        if (level < 5 || index.follows(reader, ref, budget)) this.#wait(reader, level);
      });
      if (budget.visits - checkpoint >= 2048) {
        yield;
        budget.check();
        checkpoint = budget.visits;
      }
    }
  }

  #waits(step: CalculationStep): boolean {
    for (const id of step.members) {
      this.budget.step();
      if ((this.#waiting.get(id) ?? 0) > this.#level) return true;
    }
    return false;
  }

  // One node and one read each. A range can need more. The reserve of the meter covers a small
  // one, and a formula that needs more than the rest of the pass is refused alone.
  #estimate(id: number): number {
    return 1 + 2 * (this.frame.index.formula(id).tree?.nodes.length ?? 0);
  }

  /** Whether a formula shares the free steps with the others that wait. */
  #shares(id: number): boolean {
    const level = this.#large.get(id);
    return level === 2 || level === 5;
  }

  /** Count the formulas that still wait, and let each meter enter its next stage. */
  #enter(queue: readonly CalculationStep[]): void {
    for (const meter of this.#meters) meter.waiting = meter.peers = 0;
    let again = false;
    for (const step of queue) {
      if (step.kind === 'cycle') again = true;
      for (const id of step.members) {
        this.budget.step();
        const meter = this.#meterOf(id);
        meter.waiting += this.#estimate(id);
        if (this.#shares(id)) meter.peers++;
      }
    }
    for (const meter of this.#meters) {
      meter.stage = STAGES[this.#level]!;
      if (again) meter.keep();
    }
  }
  #meterOf: (id: number) => WorkMeter = () => {
    throw new TypeError('No meter');
  };

  /**
   * The steps of one pass: unrelated formulas, then those that wait. The caller settles each
   * step before it asks for the next one. `open` tells whether a formula with new reads still
   * has no value, and `again` whether another pass can follow.
   */
  *stages(
    steps: readonly CalculationStep[],
    meterOf: (id: number) => WorkMeter,
    open: () => boolean,
    again: () => boolean
  ): Generator<CalculationStep, void> {
    this.cut = false;
    if (!this.enabled) {
      yield* steps;
      return;
    }
    this.#meterOf = meterOf;
    for (const meter of this.#meters) meter.open();
    let queue = steps;
    for (this.#level = 0; queue.length && this.#level < STAGES.length; this.#level++) {
      if (this.#level) {
        // A large call must not use the steps that these small formulas still need.
        this.cut = this.#level === 1 && open() && again();
        if (this.cut) break;
        this.#enter(queue);
      }
      const rest: CalculationStep[] = [];
      for (const step of queue) {
        if (this.#waiting.size && this.#waits(step)) {
          rest.push(step);
          continue;
        }
        if (this.#level)
          for (const id of step.members) {
            const meter = meterOf(id);
            meter.own = this.#estimate(id);
            meter.waiting -= meter.own;
            if (this.#shares(id)) meter.peers--;
          }
        this.#postponed = false;
        const before = open();
        yield step;
        if (this.#postponed) rest.push(step);
        // The next pass can calculate this step, so leave steps for it.
        if (this.#level && !before && open() && again())
          for (const meter of this.#meters) {
            meter.keep();
            meter.certain = true;
          }
      }
      queue = rest;
    }
    this.#level = STAGES.length;
    this.#later = true;
    for (const meter of this.#meters) {
      meter.stage = 'early';
      meter.later = true;
    }
  }
}
