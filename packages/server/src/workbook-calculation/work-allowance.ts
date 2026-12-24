/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// A call over a large range must not use the work of unrelated formulas. One meter still
// counts every step of a pass, including probes, refused calls and repeated passes. A large
// call receives an allowance inside that meter before its work starts. A call that would pass
// the allowance has no value. Its reason is work-limit. A save keeps its stored x:v
// (ST_Xstring, ECMA-376 Part 1, 18.3.1.96).
//
// - An expensive call (`expensive-calls.ts`) waits for all other formulas, and then shares the
//   free steps with the other expensive calls.
// - A measured call (`measured-calls.ts`) runs in its normal place while it is small. A large
//   one waits for the small formulas, and can then use all the free steps.
// - A formula that waits keeps the results of its finished calls. So it does not use their steps
//   again when it starts again in the same pass.
// - A formula that waited can use the rest of the pass. It is refused alone when it needs more.
// - A formula that was refused in an earlier run waits for the other large ones, unless it can
//   have many more steps than before. It then uses all the free steps, so equal formulas get
//   their results one after the other. It never uses steps that were too few already.
// - An edit or a volatile input can change the work of a refused formula, so it can try the same
//   number of steps again. It runs after the other refused ones.
// - A formula that a volatile input starts again waits for all the refused ones that can keep
//   their results. Else it could take the same steps from them in each run. One of them then gets
//   all the free steps at once. When that turn gives no result, the volatile formulas go first in
//   the next run. So many formulas that never fit take at most every second run from them.
//
// The allowance never raises MAX_RUN_STEPS. In the first pass of a run, a formula that did not
// wait still stops the whole run at that cap and publishes nothing. A later pass has the results
// of the first one, so it refuses that formula alone. An explicit step limit stops the run for
// every formula, so a request with its own limit has no separate allowance.
import { unsupported, type Unsupported } from '../formula/formula-values';
import { CapReached, RunCounter } from '../formula-engine/engine-limits';
import type { Reference, StackValue } from '../formula-engine/evaluate';
import { FUNCTIONS } from '../formula-engine/functions';
import type {
  FunctionArg,
  FunctionCall,
  FunctionContext,
  FunctionEntry,
} from '../formula-engine/functions/table';
import type { FormulaInput } from '../formula-engine/graph';
import { isMeasured, SEARCH_CALLS, TOTAL_CALLS } from './measured-calls';
import type { RangeSums } from './range-sums';

/** The part of a pass that dependent formulas can use after the expensive calls. */
const RESERVE = 1 / 16;
/** The most that one call takes from the free steps while another expensive formula waits. */
const SHARE = 3 / 4;
/** A small call keeps this many steps even when a later pass could need them. */
const SMALL = 1 / 64;
/**
 * A part of `SMALL` that a formula gets in addition when a volatile one gives up its result. The
 * other formulas can use a few steps less in a later run. That must not start it again.
 */
const MARGIN = 1 / 1024;
/** Try a refused formula before the other large ones only with this many times its last steps. */
const RETRY = 5 / 4;
/** Do not evaluate a formula again when the work before its large call was this large. */
const REPEATABLE = 1 / 8;
/** The steps of a measured call in its normal place, in addition to its known cells. */
const TRIAL = 1 / 256;
/** The most that the measured calls use together before the unrelated formulas finish. */
const PLACED = 3 / 4;
/** The most that one of them uses of the rest of that part. So small calls run before large ones. */
const IN_PLACE = 1 / 16;
/** Check the size of each formula before it starts when the calls used this much. */
const CROWDED = 1 / 4;
/** A total of fewer cells costs less than its lookup. */
const MIN_TOTAL_CELLS = 32;
/** A call with fewer steps costs less than the record of its result. */
const MIN_KEPT_STEPS = 32;
/** The longest text that a formula keeps while it waits. */
const MAX_KEPT_TEXT = 128;

// The subclass passes every handler that lets a reached cap through. Only the call or the
// formula that owns the allowance handles it. A real CapReached is never caught here.
class AllowanceReached extends CapReached {}
const EXHAUSTED = new AllowanceReached('run-steps');

/** Leaves the evaluation of a formula that must wait. It carries no result. */
export const POSTPONED = Symbol('postponed');

/**
 * The result of a formula that needs more steps than its allowance. Every refusal of the
 * budget has its reason from here. `name` is the call that stopped, when there is one.
 */
export function overBudget(name: string | undefined): Unsupported {
  return name === undefined ? unsupported('work-limit') : unsupported('work-limit', name);
}

/**
 * How a meter treats a large call. `direct` applies no allowance. The other stages run in this
 * order: small formulas, then large measured calls, then expensive calls, then the formulas that
 * an earlier run refused with a large allowance. Those in `last` cannot have more steps than
 * before, but their work can be different now. The formulas that yield to all of these have the
 * same two turns after them. Each formula waits with its inputs.
 */
export type Stage =
  'direct' | 'early' | 'measured' | 'late' | 'refused' | 'last' | 'yielded' | 'yielded-last';
/**
 * The stage that a postponed formula waits for: 1 `measured`, 2 `late`, 3 `refused`, 4 `last`,
 * 5 `yielded`, 6 `yielded-last`.
 */
export type Level = 1 | 2 | 3 | 4 | 5 | 6;

/** What a formula used before a refusal. */
export interface Tried {
  /** These steps are too few while its inputs stay the same, or 0 when they can have changed. */
  readonly few: number;
  /** The most steps that it ever had. They only decide its place in the order. */
  readonly most: number;
}
export const UNTRIED: Tried = { few: 0, most: 0 };

/** A call that a formula finished before it had to wait. */
interface FinishedCall {
  readonly value: Exclude<StackValue, { kind: 'unsupported' | 'reference' | 'array' }>;
  /** What the call and its arguments read, for a formula with a trace. */
  readonly reads: readonly FormulaInput[];
  /** The position of the next call after this one and its arguments. */
  readonly next: number;
  readonly steps: number;
}
/**
 * The finished calls of one formula by position. The formula had read only inputs with their
 * final value for the pass, and no function changes its result within a run. So a second start in
 * the same pass finds the same calls. Never use them in another pass or for another formula.
 */
export type FinishedCalls = Map<number, FinishedCall>;

/** The size of a reference. Never visit its cells here. */
export const cellsOf = ({ areas }: Pick<Reference, 'areas'>): number => {
  let cells = 0;
  for (const { top, left, bottom, right } of areas)
    cells += (bottom - top + 1) * (right - left + 1);
  return cells;
};

/** The step meter of one pass, with an inner ceiling while a large call works. */
export class WorkMeter extends RunCounter {
  stage: Stage = 'direct';
  /** Estimated steps of the formulas that wait on this meter, without the current one. */
  waiting = 0;
  /** The estimated steps of the current formula. */
  own = 0;
  /** Expensive formulas that wait on this meter, without the current one. */
  peers = 0;
  /** Steps that another pass can need. It repeats only the formulas with no result. */
  repeat = 0;
  /** Another pass must follow, so each formula leaves `repeat` steps. */
  certain = false;
  /** An earlier pass has results, so no formula can stop the run at the cap. */
  later = false;
  /** The most steps that the current formula could use before it reached its allowance. */
  offered = 0;
  /** The stage that the current formula must wait for, when it was postponed. */
  level: Level = 1;
  /** The references of the calls that reached their allowance in the current formula. */
  refused: Reference[] | undefined;
  /** The first refusal of the current formula. */
  refusal: Unsupported | undefined;
  /** The totals of this pass. */
  totals: RangeSums | undefined;
  /** Reports an input of the current formula that a kept total covers. */
  observe: ((input: FormulaInput) => void) | undefined;
  /** The measured calls used much of this pass. The next large ones wait at no cost. */
  crowded = false;
  /** The reads of the current formula, when it has a trace. */
  trace: readonly FormulaInput[] | undefined;
  /** The finished calls of the current formula. The caller gives them back at its next start. */
  finished: FinishedCalls | undefined;
  /** The position of the next measured or expensive call in the current formula. */
  position = 0;
  /** The steps that the current formula did not repeat, because it had finished these calls. */
  reused = 0;
  /** The steps of the finished calls of this start. */
  private held = 0;
  /** The current formula read an input with no value. */
  private unsure = false;
  private placed = 0;
  /** The size of the calls that needed more work than their cells can still run early. */
  private largest = Number.POSITIVE_INFINITY;
  private ceiling = Number.POSITIVE_INFINITY;
  private exhausted = false;
  private started = 0;
  /** The steps of the current formula for totals that the pass keeps. */
  private saved = 0;
  private tried = UNTRIED;
  /** The current formula lets those that have the turn go first. */
  private yields = false;
  /** A volatile formula waits for the current one, so one turn must be enough for it. */
  private whole = false;

  /** Start one pass. The steps of the earlier passes stay counted. */
  open(): void {
    this.waiting = this.own = this.peers = this.repeat = this.placed = 0;
    this.certain = this.crowded = false;
    this.largest = Number.POSITIVE_INFINITY;
  }

  /** Leave steps for another pass. */
  keep(): void {
    this.repeat = Math.min(this.steps, Math.floor(this.maxSteps * RESERVE));
  }

  /** Start one formula, with its record when an earlier run or pass refused it. */
  begin(
    tried: Tried = UNTRIED,
    observe?: (input: FormulaInput) => void,
    yields = false,
    whole = false
  ): void {
    this.yields = yields;
    this.whole = whole;
    this.started = this.steps;
    this.saved = this.held = this.position = this.reused = 0;
    this.unsure = false;
    this.trace = this.finished = undefined;
    this.tried = tried;
    this.offered = 0;
    this.refused = this.refusal = undefined;
    this.observe = observe;
    this.exhausted = false;
    const alone = this.stage !== 'direct' && (this.stage !== 'early' || this.later);
    this.ceiling = alone
      ? this.maxSteps - (this.certain ? this.repeat : 0)
      : Number.POSITIVE_INFINITY;
  }

  // Infinity makes this comparison free of effect in the first early stage. An invalid count
  // compares false and reaches the check of the pass.
  override step(units = 1): void {
    if (units > this.ceiling - this.steps) {
      this.exhausted = true;
      this.offered = Math.max(this.offered, this.ceiling - this.started + this.reused);
      throw EXHAUSTED;
    }
    super.step(units);
  }

  /** Whether `error` ends only the current formula. The evaluator rebuilds the error. */
  spent(error: unknown): boolean {
    return this.exhausted && error instanceof CapReached && error.cap === 'run-steps';
  }

  private wait(level: Level): never {
    this.level = !this.yields ? level : level === 4 ? 6 : 5;
    throw POSTPONED;
  }
  /** Whether the current formula can start again at a low cost. */
  private get repeatable(): boolean {
    return this.steps - this.started - this.saved - this.held <= this.maxSteps * REPEATABLE;
  }
  /** The steps of a large call that cannot wait. */
  private get inPlace(): number {
    const left = this.maxSteps - this.steps - this.waiting;
    return Math.max(0, Math.floor((left - this.maxSteps * RESERVE) * (1 - SHARE)));
  }

  /**
   * The steps of a call in a formula that waited. The formulas that no run refused get only
   * `share` of the free steps. A share that was too small stays too small, so a refused formula
   * gets all of them. It first leaves them to the others, unless its share alone is much more
   * than it had. Its readers have no result without it. So when the free steps are not more than
   * the steps that were too few, it can use `all`, which leaves no steps for the formulas that
   * wait. It can do so only once for each number of steps, because a refusal records them. It
   * does so at once when a volatile formula gives up its result for this turn (`whole`).
   */
  private offer(steps: number, share: number, all: number): number {
    const { few, most } = this.tried;
    // A later run must calculate the finished calls again, so count them in full.
    const used = this.steps - this.started + this.reused;
    const left = Math.max(0, Math.floor(most ? steps : share));
    const last = this.stage === 'last' || this.stage === 'yielded-last';
    const turn = last || this.stage === 'refused' || this.stage === 'yielded';
    // It can have waited for a refused input until now, and not for the other refused ones.
    const early = this.stage !== 'yielded' && this.stage !== 'yielded-last';
    if (this.yields && early && this.repeatable) return this.wait(3);
    if (most && !last && this.repeatable) {
      if (!turn && used + share < most * RETRY) return this.wait(3);
      const total = used + left;
      if (total > few && total <= most) return this.wait(4);
    }
    if (this.whole && most && used + all > few) return Math.floor(all + this.maxSteps * MARGIN);
    if (used + left > few) return left;
    return turn && used + all > few ? Math.floor(all) : 0;
  }

  /** The steps of the next expensive call, or `POSTPONED` while unrelated formulas remain. */
  expensive(): number {
    if (this.stage === 'early' || this.stage === 'measured')
      return this.repeatable ? this.wait(2) : this.inPlace;
    const max = this.maxSteps;
    const left = max - this.steps - this.waiting;
    const small = Math.floor(max * SMALL);
    // With nothing else to run, keep only enough for the rest of this formula.
    const rest = left - (this.waiting > 0 ? max * RESERVE : small);
    const least = Math.min(small, rest);
    const free = rest - this.repeat;
    const share = Math.max(this.peers ? free * SHARE : free, least);
    return this.offer(Math.max(free, least), share, max - this.steps - small - this.repeat);
  }

  /** The most cells of a measured call that runs in its normal place. */
  get room(): number {
    const part = Math.floor((this.maxSteps * PLACED - this.placed) * IN_PLACE);
    return Math.max(0, Math.min(part, this.largest));
  }

  /** The steps of the next ordinary call. A `trial` can still wait when they are too few. */
  ordinary(): { left: number; trial: boolean } {
    const max = this.maxSteps;
    if (this.stage === 'early')
      return this.repeatable
        ? { left: this.room ? Math.floor(max * TRIAL) : 0, trial: true }
        : { left: this.inPlace, trial: false };
    // Half the estimate is near the least work of the formulas that wait. More than that
    // could refuse a call although every formula fits.
    const left = this.ceiling - this.steps - this.own;
    const most = left - Math.min(this.waiting / 2, max * RESERVE);
    const free = Math.max(most, Math.min(max * SMALL, left));
    return { left: this.offer(free, free, left), trial: false };
  }

  /** Admit the cells of one reference to a trial, or let the formula wait. */
  admit(call: { left: number; cells: number }, reference: Reference, search: boolean): void {
    const cells = cellsOf(reference);
    if (cells <= this.room) {
      call.left += cells;
      call.cells += cells;
    } else if (!search) this.wait(1);
  }
  /** A trial that was too small. Later calls of half its size wait, so few steps are lost. */
  overrun(cells: number): never {
    this.crowded = true;
    this.largest = Math.floor(Math.min(this.room, cells || this.maxSteps * TRIAL) / 2);
    return this.wait(1);
  }
  /** Count a call that finished in its normal place. */
  place(steps: number): void {
    this.placed += steps;
    if (this.placed >= this.maxSteps * CROWDED) this.crowded = true;
  }
  /** A kept total costs almost nothing when the formula starts again. */
  kept(steps: number): void {
    this.saved += steps;
  }
  /** The place in the current formula where a call starts. */
  mark() {
    const { steps, saved, held, reused, trace } = this;
    return { steps, saved, held, reused, reads: trace?.length ?? 0, position: this.position++ };
  }
  /** Keep a finished call. The steps of the pass limit how many calls can be kept. */
  finish(from: ReturnType<WorkMeter['mark']>, value: StackValue): void {
    const steps = this.steps - from.steps;
    if (steps < MIN_KEPT_STEPS || this.unsure || this.refusal) return;
    if (value.kind === 'unsupported' || value.kind === 'reference' || value.kind === 'array')
      return;
    if (value.kind === 'string' && value.text.length > MAX_KEPT_TEXT) return;
    const call: FinishedCall = {
      value,
      reads: this.trace?.slice(from.reads) ?? [],
      next: this.position,
      steps: steps + this.reused - from.reused,
    };
    (this.finished ??= new Map()).set(from.position, call);
    // The arguments can hold kept totals and finished calls. Count their steps only once.
    this.held = from.held + steps - (this.saved - from.saved);
  }
  /** Give the finished call at this position its reads again. The formula skips its arguments. */
  reuse(position: number): StackValue | undefined {
    const call = this.finished?.get(position);
    if (!call) return;
    this.step();
    for (const input of call.reads) this.observe?.(input);
    this.position = call.next;
    this.reused += call.steps;
    return call.value;
  }
  /**
   * The current formula read an input with no value. The input can have one at the next start, or
   * it can refuse the whole formula. So the formula must read it again and keeps no call.
   */
  forget(): void {
    this.unsure = true;
    this.finished = undefined;
    this.held = 0;
  }

  /** A local array call evaluates its own arguments, outside LimitedCall. */
  localWork(name: string, run: () => StackValue | undefined): StackValue | undefined {
    if (this.stage === 'direct') return run();
    const result = this.within({ left: this.expensive() }, run);
    if (!(result instanceof AllowanceReached)) return result;
    const refusal = overBudget(name);
    this.refusal ??= refusal;
    this.refused ??= [];
    return refusal;
  }

  /** Run one part of a call. The allowance counts the work even when it throws. */
  within<T>(call: { left: number }, work: () => T): T | typeof EXHAUSTED {
    const outer = this.ceiling;
    const before = this.steps;
    this.ceiling = Math.min(outer, before + call.left);
    try {
      return work();
    } catch (error) {
      if (error !== EXHAUSTED) throw error;
      this.exhausted = false;
      return EXHAUSTED;
    } finally {
      call.left -= this.steps - before;
      this.ceiling = outer;
    }
  }
}

interface Rule {
  readonly name: string;
  readonly expensive?: true;
  /** The call can stop before the end of its range. */
  readonly search?: boolean;
  /** One pass can use the result over one range again. */
  readonly total?: boolean;
  /** The call has an allowance in each stage, so its position in a formula never changes. */
  readonly fixed: boolean;
}

// The evaluator evaluates an argument between `next` and `take`. That work belongs to the
// argument, not to this call. A nested large call has its own allowance.
class LimitedCall implements FunctionCall {
  left: number;
  /** The cells that the trial of this call covers. */
  cells = 0;
  readonly #start: number;
  readonly #from: ReturnType<WorkMeter['mark']> | undefined;
  readonly #trial: boolean;
  readonly #references: Reference[] = [];
  readonly #call: FunctionCall | typeof EXHAUSTED;
  #refusal: Unsupported | undefined;
  #key: string | undefined;
  #known: StackValue | undefined;

  constructor(
    private readonly rule: Rule,
    private readonly count: number,
    private readonly meter: WorkMeter,
    start: () => FunctionCall
  ) {
    this.#start = meter.steps;
    this.#from = rule.fixed ? meter.mark() : undefined;
    this.#known = this.#from && meter.reuse(this.#from.position);
    if (this.#known) {
      this.left = 0;
      this.#trial = false;
      this.#call = EXHAUSTED;
      return;
    }
    const { left, trial } = rule.expensive
      ? { left: meter.expensive(), trial: false }
      : meter.ordinary();
    this.left = left;
    this.#trial = trial;
    this.#call = this.#run(start);
  }

  #run<T>(work: () => T): T | typeof EXHAUSTED {
    const { meter } = this;
    const result = meter.within(this, work);
    if (result === EXHAUSTED && !this.#refusal) {
      if (this.#trial) meter.overrun(this.cells);
      this.#refusal = overBudget(this.rule.name);
      meter.refusal ??= this.#refusal;
      (meter.refused ??= []).push(...this.#references);
    }
    return result;
  }

  #part<T>(work: (call: FunctionCall) => T): T | undefined {
    const call = this.#call;
    if (this.#refusal || this.#known || call === EXHAUSTED) return undefined;
    const result = this.#run(() => work(call as FunctionCall));
    return result === EXHAUSTED ? undefined : (result as T);
  }

  /** Use the total that an earlier formula of this pass found for the same cells. */
  #total({ sheet, areas }: Reference): boolean {
    const { totals, observe } = this.meter;
    const { rule, count, meter } = this;
    if (!totals || !rule.total || count !== 1 || areas.length !== 1 || sheet.length > 128)
      return false;
    const { top, left, bottom, right } = areas[0]!;
    if ((bottom - top + 1) * (right - left + 1) < MIN_TOTAL_CELLS) return false;
    // `RangeSums` uses the key without a name for SUM.
    const key = `${top},${left},${bottom},${right},${sheet}`;
    this.#key = rule.name === 'SUM' ? key : `${rule.name}:${key}`;
    const value = totals.get(this.#key);
    if (value === undefined) return false;
    meter.step();
    // The formula still depends on every cell of the range.
    observe?.({ sheet, areas: [areas[0]!], start: 0 });
    this.#known = { kind: 'number', value };
    return true;
  }

  next(): number | undefined {
    return this.#part((call) => call.next());
  }
  take(index: number, value: FunctionArg): void {
    if (value?.kind === 'reference' && !this.#refusal) {
      this.#references.push(value);
      if (this.#total(value)) return;
      if (this.#trial) this.meter.admit(this, value, this.rule.search === true);
    }
    this.#part((call) => call.take(index, value));
  }
  value(): StackValue {
    const { meter } = this;
    const value = this.#part((call) => call.value());
    if (this.#known) return this.#known;
    if (this.#refusal) return this.#refusal;
    const steps = meter.steps - this.#start;
    if (this.#trial) meter.place(steps);
    if (this.#key !== undefined && value!.kind === 'number') {
      meter.totals?.set(this.#key, value!.value);
      meter.kept(steps);
    } else if (this.#from) meter.finish(this.#from, value!);
    return value!;
  }
}

/** Marks an entry with an allowance. A copy of the entry keeps the mark. */
const LIMITED = Symbol('limited');
function limit(
  entry: FunctionEntry,
  rule: Rule,
  applies: (meter: WorkMeter) => boolean
): FunctionEntry {
  return {
    ...entry,
    start(count: number, context: FunctionContext) {
      const { counter } = context;
      return counter instanceof WorkMeter && applies(counter)
        ? new LimitedCall(rule, count, counter, () => entry.start(count, context))
        : entry.start(count, context);
    },
  };
}

/** Give each named entry an allowance. A meter without stages runs the entry unchanged. */
export function withAllowances(
  entries: ReadonlyMap<string, FunctionEntry>,
  names: Iterable<string>
): Map<string, FunctionEntry> {
  const result = new Map(entries);
  for (const name of names) {
    const entry = entries.get(name);
    if (!entry) throw new TypeError(`No calculation entry for ${name}`);
    const own = limit(
      entry,
      { name, expensive: true, fixed: true },
      (meter) => meter.stage !== 'direct'
    );
    result.set(name, Object.assign(own, { [LIMITED]: true }));
  }
  return result;
}

/**
 * The table of one run with stages. It adds the first function set, so a large lookup or total
 * can wait too. A call that is neither expensive nor measured has an allowance only in a
 * formula that waited. A caller can change its own table between runs, so make a new one for
 * each run. An entry gets its allowance when a formula first asks for it.
 */
export class StagedFunctions extends Map<string, FunctionEntry> {
  constructor(private readonly functions: ReadonlyMap<string, FunctionEntry>) {
    super();
  }
  override has(name: string): boolean {
    return this.functions.has(name) || FUNCTIONS.has(name);
  }
  override get(name: string): FunctionEntry | undefined {
    const known = super.get(name);
    if (known) return known;
    const own = this.functions.get(name);
    const entry = own ?? FUNCTIONS.get(name);
    if (!entry) return undefined;
    const measured = isMeasured(name);
    const total = !own && TOTAL_CALLS.has(name);
    const rule = { name, search: SEARCH_CALLS.has(name), total, fixed: measured };
    const result = Object.hasOwn(entry, LIMITED)
      ? entry
      : limit(entry, rule, ({ stage }) => stage !== 'direct' && (measured || stage !== 'early'));
    super.set(name, result);
    return result;
  }
}
