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
  MAX_FORMULA_CELLS,
  resolveEngineLimits,
} from '../formula-engine/engine-limits';
import type { FormulaInput } from '../formula-engine/graph';
import { SharedRanges } from '../formula-engine/criteria/shared-ranges';
import { evaluateCell } from '../formula-engine/run';
import type { FunctionEntry } from '../formula-engine/functions';
import { GRAPH_PASSES, GraphStopped, type GraphBudget } from './budget';
import type { Binding, TracedInput } from './bindings';
import { DYNAMIC } from './dynamic';
import { LateWork } from './late-work';
import { RangeSums } from './range-sums';
import { schedule, type CalculationOrder, type CalculationStep } from './order';
import {
  overBudget,
  POSTPONED,
  StagedFunctions,
  type Tried,
  type WorkMeter,
} from './work-allowance';
import type { GraphRevision } from './revision';
import type { AggregateProfile } from '../formula-engine/families/aggregate/profile';
import { rowReader } from '../workbook-source/row-visibility';
import { cellSamples } from './samples';
import type { DeferredTables } from './request/tables';

export interface RunScope {
  readonly targets?: ReadonlySet<number>;
  readonly full?: boolean;
  readonly forceTargets?: boolean;
  readonly dirtySheet?: string;
  /** Try the formulas again that a work limit refused in an earlier run. */
  readonly retry?: boolean;
  readonly deferred?: DeferredTables;
  readonly mode?: import('../workbook-results/calc-settings').CalcMode;
  readonly now?: number;
  readonly randomSeed?: number | undefined;
  /** Spread large writer jobs across the resident passes before any formula runs. */
  readonly balancePasses?: boolean;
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
  /** The record of a formula that a work limit refused. */
  readonly tried: (id: number) => Tried;
  /**
   * Whether this run refused a call of the formula. The reason of its result can still be
   * another input that has no value.
   */
  readonly refused: (id: number) => boolean;
  /** Whether the volatile formulas go before the refused ones in the next run. */
  readonly owed: boolean;
}

function sameInput(x: FormulaInput, y: FormulaInput, budget: GraphBudget): boolean {
  budget.step();
  if (x.metadata !== y.metadata || x.sheet !== y.sheet || x.areas.length !== y.areas.length)
    return false;
  for (let j = 0; j < x.areas.length; j++) {
    budget.step();
    const p = x.areas[j]!,
      q = y.areas[j]!;
    if (p.top !== q.top || p.left !== q.left || p.bottom !== q.bottom || p.right !== q.right)
      return false;
  }
  return true;
}
function isPrefix(
  a: readonly FormulaInput[],
  b: readonly FormulaInput[],
  budget: GraphBudget
): boolean {
  if (a.length > b.length) return false;
  for (let i = 0; i < a.length; i++) if (!sameInput(a[i]!, b[i]!, budget)) return false;
  return true;
}
/**
 * Whether `b` holds the reads `a` in the same order. The trace of a refused formula has gaps,
 * because the evaluation continues after a refused call but never reports the range of that call.
 */
function isPart(
  a: readonly FormulaInput[],
  b: readonly FormulaInput[],
  budget: GraphBudget
): boolean {
  let i = 0;
  for (let j = 0; i < a.length && j < b.length; j++) if (sameInput(a[i]!, b[j]!, budget)) i++;
  return i === a.length;
}

// A refused call can read a range that it never finished. Publish the whole
// range, so clearing part of it can calculate the formula again. These are
// possible reads. They never order a pass of this run or of a later one, because a
// cycle through one of them is not proven (x:f, CT_CellFormula, ECMA-376 Part 1,
// 18.3.1.40). Such a cycle has no order, so each run could spend its steps on a
// total that reads a refused one, and never reach the refused one.
function includeRefused(
  reads: readonly FormulaInput[],
  refused: NonNullable<WorkMeter['refused']>,
  budget: GraphBudget
): readonly TracedInput[] {
  const all: TracedInput[] = [...reads];
  for (const { sheet, areas } of refused)
    for (const area of areas) {
      const input = { sheet, areas: [area], start: 0, possible: true } as const;
      if (all.some((known) => isPrefix([known], [input], budget))) continue;
      budget.charge('graph-references', 1);
      all.push(input);
    }
  return all;
}

/** The reads that an earlier run traced, or the static ones, without the possible reads. */
function knownReads({ inputs }: Binding, budget: GraphBudget): readonly FormulaInput[] {
  // The possible reads are always the last ones.
  let end = inputs.length;
  while (end && inputs[end - 1]!.possible) {
    budget.step();
    end--;
  }
  return end === inputs.length ? inputs : inputs.slice(0, end);
}

/** What a later pass of the same run can use again. */
interface Pass extends Pick<Evaluation, 'results' | 'reads' | 'order'> {
  /**
   * The settled results of the members of a possible cycle. Such a formula read no other member
   * without a result, so its actual reads leave the cycle. No formula of the same pass sees them.
   */
  readonly outside: ReadonlyMap<number, FormulaResult>;
}

/**
 * A large call that a pass finished, although its formula has no value. An input has none. The
 * next pass gives the same result when each input is the same.
 */
interface Finished extends Outcome {
  readonly pass: number;
}
interface Outcome {
  readonly result: FormulaResult;
  readonly trace: readonly FormulaInput[];
  readonly refused?: WorkMeter['refused'];
  /** The missing inputs that could still get a result. A read of one traces its whole range. */
  readonly waited?: ReadonlySet<number>;
}

/** The function that a refusal names when the steps end outside a call. */
function firstCall({ tree }: Binding, budget: GraphBudget): string | undefined {
  for (const node of tree?.nodes ?? []) {
    budget.step();
    if (node.kind === 'call') return node.name;
  }
  return;
}

// The candidate edges never replace live edges while a run can still
// change its mind. An actual read can expose a new prerequisite or break
// a cycle through a skipped IF argument (18.17.7.147 and 18.17.7.148).
// A later pass keeps each settled result, so it pays only for the formulas
// that still need a value.
// The length of a chain does not bound the number of passes. Stop an
// unstable selector without publishing any part of the last pass.
// Charge every pass to the job, but limit changes per selector. A long
// acyclic chain can expose one previously unknown selector on each pass.
const MAX_EDGE_CHANGES = 16;
// The visits that another pass and the publication need, as a part of the visits of this pass.
// The publication of a large workbook needs about 0.6 of a pass.
const NEXT_PASS = 5 / 3;

/**
 * Whether a later pass of the same run can use this result. Each input of such a result was
 * final. Only a missing input or a possible cycle can end in another order.
 */
const settled = (result: FormulaResult) =>
  result.kind !== 'unsupported' ||
  (result.reason !== 'input-not-calculated' && result.reason !== 'circular-reference');

export function* execute(
  frame: GraphRevision,
  scope: RunScope,
  proof: ReadonlyMap<number, FormulaResult>,
  budget: GraphBudget,
  functions: ReadonlyMap<string, FunctionEntry> = DYNAMIC,
  /** The formulas that a work limit refused in an earlier run, with their records. */
  limited?: ReadonlyMap<number, Tried>,
  /** `owed` of the last run. */
  owed = false
): Generator<void, Evaluation> {
  const { index, inputs } = frame;
  // A nested total is recognized in the bound x:f tree (CT_CellFormula,
  // ECMA-376 Part 1, 18.3.1.40 and 18.17.7.305). Never search its text or x:v.
  let facts: AggregateProfile | undefined;
  function rowFacts(): AggregateProfile {
    return (facts ??= {
      rowState: rowReader(frame.snapshot, inputs.source, budget.step),
      totalCall(sheet, row, col) {
        budget.step();
        const at = index.at({ sheet, row, col });
        if (at === undefined) return 'none';
        const other = index.formula(at);
        if (!other.tree) return;
        return other.total ?? 'none';
      },
    });
  }
  const observed = new Map<number, readonly FormulaInput[]>();
  // A cycle that an earlier run proved. An edit of a member, or of a cell that selects one of its
  // reads, makes each member dirty, and the planner takes each dirty formula first. A forced
  // member must find the others of its cycle again.
  const circular = (id: number) => {
    const known = proof.get(id);
    return (
      known?.kind === 'unsupported' && known.reason === 'circular-reference' && !scope.forceTargets
    );
  };
  // The planner checks the inputs that can change without an edit. So a formula with no value
  // also stands, unless a work limit refused it. Without this, each request would calculate a
  // real cycle and its large readers again, before the unrelated totals that still wait.
  const verified = (id: number) => {
    if (scope.deferred?.has(id)) return false;
    const known = proof.get(id);
    if (known === undefined || frame.dirty.has(id)) return false;
    if (known.kind !== 'unsupported' || circular(id)) return true;
    return !!scope.retry && known.reason === 'input-not-calculated' && !limited?.has(id);
  };
  // Each engine pass can evaluate up to MAX_FORMULA_CELLS distinct formulas.
  // The resident graph admits eight such passes. Assign an id once so
  // discovery and retries always spend the same pass budget. An explicit
  // step limit applies across the entire request. Text has one job limit.
  const limits = resolveEngineLimits(scope.limits);
  const buckets =
    index.size > MAX_FORMULA_CELLS && scope.limits?.maxRunSteps === undefined
      ? new Map<number, WorkMeter>()
      : undefined;
  // Equal counts make the last pass useful even for a formula with many
  // operations. Pick the partition once. A full pass still stops the
  // entire request, without borrowing work or repeating a formula.
  const passSize = scope.balancePasses ? Math.ceil(index.size / GRAPH_PASSES) : MAX_FORMULA_CELLS;
  const late = new LateWork(frame, budget, scope.limits?.maxRunSteps === undefined, limited, owed);
  const table = new StagedFunctions(functions);
  let active = late.meter(limits);
  let work = 0;
  let textUnits = 0;
  function meter(id: number) {
    if (!buckets) return active;
    const known = buckets.get(id);
    if (known) return known;
    if (buckets.size >= budget.limits.formulas) throw new GraphStopped('formulas');
    if (buckets.size && buckets.size % passSize === 0) active = late.meter(limits);
    buckets.set(id, active);
    return active;
  }
  /** The value of an input in one pass. An input with a refusal has none. */
  function valueOf(
    input: number,
    results: ReadonlyMap<number, FormulaResult> | undefined,
    required: ReadonlySet<number> | undefined
  ) {
    const value = required?.has(input)
      ? results?.get(input)
      : verified(input)
        ? proof.get(input)
        : undefined;
    return value?.kind === 'unsupported' ? undefined : value;
  }
  /** Whether an input can still get its result in this pass. */
  const waits = (
    input: number,
    results: ReadonlyMap<number, FormulaResult> | undefined,
    required: ReadonlySet<number> | undefined
  ) =>
    !scope.deferred?.has(input) &&
    !results?.has(input) &&
    !(required && !required.has(input) && verified(input));
  let evaluations = 0;
  // Discovery reads proofs only, and they stay the same for the whole request.
  const probes = new SharedRanges();
  let checkpoint = 0;
  function* pause() {
    const total = work + budget.visits;
    if (total - checkpoint < 2048) return;
    yield;
    budget.check();
    checkpoint = total;
  }
  function evaluate(
    id: number,
    results?: ReadonlyMap<number, FormulaResult>,
    required?: ReadonlySet<number>,
    sums?: RangeSums,
    shared = probes
  ): Outcome | undefined {
    const binding = index.formula(id);
    const trace: FormulaInput[] = [];
    let waited: Set<number> | undefined;
    const observe = binding.selective
      ? (input: FormulaInput) => {
          budget.charge('graph-references', input.areas.length);
          trace.push(input);
        }
      : undefined;
    const counter = meter(id);
    if (results && late.defers(id, counter)) {
      late.postpone(id, late.yields(id) ? 5 : 1);
      return;
    }
    const used = counter.steps;
    counter.textUnits = textUnits;
    if (results) late.start(id);
    counter.begin(late.tried(id), observe, late.yields(id), late.whole(id));
    counter.totals = sums;
    if (results) {
      counter.trace = trace;
      counter.finished = late.finished(id);
    }
    let key: string | undefined;
    let result: FormulaResult;
    try {
      counter.step();
      key = sums?.key(binding, budget);
      const hit = key === undefined ? undefined : sums?.get(key);
      if (hit !== undefined) {
        evaluations++;
        return { result: { kind: 'number', value: hit }, trace };
      }
      result = evaluateCell(
        inputs.source,
        binding,
        counter,
        scope.now,
        (ref) => {
          const other = index.at(ref);
          if (other === undefined) return undefined;
          const level = results && !results.has(other) ? late.holds(other) : 0;
          if (level) {
            counter.level = level;
            throw POSTPONED;
          }
          const value = valueOf(other, results, required);
          if (value === undefined) counter.forget();
          if (value === undefined && waits(other, results, required))
            (waited ??= new Set()).add(other);
          return value;
        },
        {
          functions: table,
          mode: scope.mode,
          lexical: binding.lexical,
          localWork: binding.lexical ? (name, run) => counter.localWork(name, run) : undefined,
          samples: binding.volatile
            ? cellSamples(scope.randomSeed, binding.ref, budget.step)
            : undefined,
          rowFacts: binding.visibility ? rowFacts() : undefined,
          observe,
          shared,
          pending(ref) {
            const input = index.at(ref);
            return input !== undefined && waits(input, results, required);
          },
        }
      );
    } catch (error) {
      if (error === POSTPONED) {
        late.postpone(id, counter.level, results && counter.finished);
        return;
      }
      // Only a formula that waited can use the rest of the pass and end alone.
      if (!counter.spent(error)) throw error;
      result = counter.refusal ?? overBudget(firstCall(binding, budget));
      counter.refused ??= [];
    } finally {
      work += counter.steps - used;
      textUnits = counter.textUnits;
    }
    evaluations++;
    const refused = result.kind === 'unsupported' ? counter.refused : undefined;
    if (refused) late.refuse(id, counter.offered);
    if (key !== undefined && result.kind === 'number') sums?.set(key, result.value);
    return { result, trace, refused, waited };
  }
  // Follow literal targets as the planner expands the requested set.
  // Never publish the values of these probes. A formula-valued selector
  // can acquire a different edge after computing its prerequisites.
  function discover(id: number) {
    const previous = observed.get(id);
    if (previous || !scope.targets || !index.formula(id).selective) return previous;
    // Without a trace the planner follows every edge that the formula can have.
    if (late.large(id)) return;
    const probe = evaluate(id);
    if (!probe || probe.refused) return;
    observed.set(id, probe.trace);
    return probe.trace;
  }
  /** Visit the formulas that a formula read, or can read when it has no trace. */
  function visitReads(
    id: number,
    reads: readonly FormulaInput[] | undefined,
    see: (input: number) => void
  ) {
    if (!reads) index.prerequisites(id, budget, see);
    else
      for (const { sheet, areas, metadata } of reads) {
        if (metadata) continue;
        for (const area of areas) index.inArea(sheet, area, budget, see);
      }
  }
  const finished = new Map<number, Finished>();
  /**
   * The outcome of the last pass, when each input of the formula is the same now. A real cycle
   * keeps its readers without a value. Do not calculate the large total of such a reader in each
   * pass. A later pass has fewer free steps and could refuse it. Then each request would start it
   * again, before the unrelated totals that still wait (x:f, CT_CellFormula, ECMA-376 Part 1,
   * 18.3.1.40).
   */
  function repeated(
    id: number,
    pass: number,
    last: Pass | undefined,
    results: ReadonlyMap<number, FormulaResult>,
    required: ReadonlySet<number>,
    /** Whether an input that waited, and now has no value for certain, counts as a change. */
    exact = true
  ): Outcome | undefined {
    const known = finished.get(id);
    if (!last || known?.pass !== pass - 1) return;
    let same = true;
    visitReads(id, index.formula(id).selective ? known.trace : undefined, (input) => {
      if (!same) return;
      const value = valueOf(input, results, required);
      same =
        value === valueOf(input, last.results, last.order.required) &&
        !(exact && known.waited?.has(input) && !waits(input, results, required));
    });
    return same ? known : undefined;
  }
  /**
   * The proof of a formula that still has no value, because the same inputs have none. Its own
   * large calls are not refused. Do not calculate them again in each request, before a refused
   * total that needs the same steps (x:f, CT_CellFormula, ECMA-376 Part 1, 18.3.1.40).
   */
  function blocked(
    id: number,
    { required, volatile }: CalculationOrder,
    results: ReadonlyMap<number, FormulaResult>
  ): FormulaResult | undefined {
    const known = proof.get(id);
    if (known?.kind !== 'unsupported' || known.reason !== 'input-not-calculated') return;
    if (!scope.retry || scope.full || scope.forceTargets) return;
    if (limited?.has(id) || frame.dirty.has(id) || !volatile || volatile.has(id)) return;
    let same = true;
    visitReads(id, undefined, (input) => {
      if (!same) return;
      same =
        valueOf(input, results, required) === undefined
          ? !waits(input, results, required)
          : proof.get(input)?.kind !== 'unsupported';
    });
    return same ? known : undefined;
  }
  /** Take the settled results of the last pass. Give the steps that must still run. */
  function* reuse(
    last: Pass,
    order: CalculationOrder,
    results: Map<number, FormulaResult>,
    reads: Map<number, readonly FormulaInput[]>
  ) {
    // The last pass used these results of an earlier run, but they are not current.
    const stale = new Set<number>();
    if (partial)
      for (const id of order.required) {
        budget.step();
        if (!last.order.required.has(id) && verified(id)) stale.add(id);
        yield* pause();
      }
    const usesStale = (id: number) => {
      let found = false;
      const see = (input: number) => {
        found ||= stale.has(input);
      };
      visitReads(id, observed.get(id), see);
      return found;
    };
    const rest: CalculationStep[] = [];
    for (const step of order.steps) {
      for (const id of step.members) {
        budget.step();
        const outside = last.outside.get(id);
        const result = outside ?? last.results.get(id);
        const known = result !== undefined && settled(result);
        // A new edge can put a formula in a cycle that its last result did not see.
        if (known && step.kind === 'formula' && !(stale.size && usesStale(id))) {
          results.set(id, result);
          const input = last.reads.get(id);
          if (input) reads.set(id, input);
          continue;
        }
        if (known && !outside) stale.add(id);
        if (id === step.members[0]) rest.push(step);
      }
      yield* pause();
    }
    return rest;
  }
  function readsFormula(reads: readonly FormulaInput[]): boolean {
    for (const input of reads) {
      budget.step();
      if (input.metadata) continue;
      for (const area of input.areas) if (index.hasFormula(input.sheet, area, budget)) return true;
    }
    return false;
  }
  const changes = new Map<number, number>();
  const partial = scope.targets !== undefined || scope.dirtySheet !== undefined;
  let last: Pass | undefined;
  for (let pass = 1; ; pass++) {
    budget.check();
    const start = budget.visits;
    // A formula that still has no value can end as a refusal. A partial request can have read an
    // old result, so its new reads always need another pass.
    const again = () =>
      !late.enabled ||
      partial ||
      scope.deferred !== undefined ||
      budget.limits.visits - budget.visits > NEXT_PASS * (budget.visits - start);
    const retry = scope.retry ? limited?.keys() : undefined;
    const order = yield* schedule(
      frame,
      { ...scope, retry, verified, circular, reads: discover },
      budget
    );
    late.plan(order);
    const finalReads = new Map<number, readonly FormulaInput[]>();
    const results = new Map<number, FormulaResult>();
    const outside = new Map<number, FormulaResult>();
    const sums = functions.has('SUM') ? undefined : new RangeSums();
    // A later pass can change a formula input, so no scan outlives its pass.
    const shared = new SharedRanges();
    let changed = false;
    // The formulas and cycles with new reads that have no value yet.
    const open = new Set<readonly number[]>();
    // The cycles that this pass did not prove, because the steps of a member ended. Its reads
    // come from the last pass.
    const unproven = new Set<readonly number[]>();
    const steps = last && late.enabled ? yield* reuse(last, order, results, finalReads) : undefined;
    yield* late.spread();
    for (const step of late.stages(steps ?? order.steps, meter, () => open.size > 0, again)) {
      // A component has no internal ordering. Never feed an earlier
      // member's provisional result back into the same component.
      for (const id of step.members) {
        budget.step();
        const binding = index.formula(id);
        const cycle = step.kind === 'cycle';
        const kept = cycle ? undefined : blocked(id, order, results);
        if (kept) results.set(id, kept);
        else if (!cycle || binding.selective) {
          const outcome =
            repeated(id, pass, last, results, order.required) ??
            evaluate(id, results, order.required, sums, shared);
          if (!outcome) {
            yield* late.spread();
            break;
          }
          const { result, trace, refused } = outcome;
          if (!refused && !settled(result) && (late.large(id) || limited?.has(id)))
            finished.set(id, { ...outcome, pass });
          // A later pass can reuse a result from a provisional cycle. Apply the cell format
          // before either path keeps it (x:calcPr, CT_CalcPr, ECMA-376 Part 1, 18.2.2).
          if (!cycle || settled(result)) {
            const value =
              inputs.displayed && result.kind !== 'unsupported'
                ? inputs.displayed(binding.ref, result)
                : result;
            if (cycle) outside.set(id, value);
            else results.set(id, value);
          }
          if (binding.selective) {
            const prior = observed.get(id) ?? knownReads(binding, budget);
            // Reading a longer prefix is progress. A new unresolved input
            // can stop even a single call before the next argument.
            // A refused call ends its trace early. That is not a new choice of
            // reads, unless the known edges put the formula in a cycle. When the last
            // pass finished the formula with the same values, its reads stand. The next
            // request then finds the cycle in its first pass. Without them, each request
            // would find it too late, and calculate its large totals again.
            const stands =
              refused && cycle && repeated(id, pass, last, results, order.required, false);
            if (stands) {
              finished.set(id, { ...stands, pass });
              unproven.add(step.members);
            }
            const prefix =
              !!stands ||
              isPrefix(prior, trace, budget) ||
              (refused && !cycle && isPart(trace, prior, budget));
            const longer = !stands && prior.length < trace.length;
            if (!prefix || longer) {
              if (cycle || (result.kind === 'unsupported' && !refused)) open.add(step.members);
            }
            if (!prefix) {
              const count = (changes.get(id) ?? 0) + 1;
              if (count > MAX_EDGE_CHANGES) throw new GraphStopped('unstable-reads');
              changes.set(id, count);
            }
            // A smaller range of literal cells changes invalidation, but it cannot change
            // the order of formulas in a workbook run. Keep both sides of a dependency
            // change in the check. A partial request can still need an earlier result.
            // An unresolved member must still get its next pass before a work refusal.
            if (!changed && (!prefix || longer))
              changed =
                cycle ||
                partial ||
                result.kind === 'unsupported' ||
                readsFormula(prior) ||
                readsFormula(trace);
            const reads = stands || (trace.length < prior.length && prefix) ? prior : trace;
            observed.set(id, reads);
            finalReads.set(id, refused ? includeRefused(reads, refused, budget) : reads);
          }
        }
        if (cycle) results.set(id, unsupported('circular-reference'));
        yield* pause();
      }
    }
    if (!late.cut && (!changed || !again())) {
      // Another pass could give these a value. The next explicit request tries them again.
      for (const members of [...open, ...unproven])
        for (const id of members) results.set(id, overBudget(firstCall(index.formula(id), budget)));
      if (scope.deferred) yield* scope.deferred.finish(frame, finalReads, results, budget);
      budget.check();
      return {
        results,
        reads: finalReads,
        order,
        passes: pass,
        evaluations,
        steps: work,
        textUnits,
        tried: (id) => late.tried(id),
        refused: (id) => late.refused(id),
        owed: late.owes(results, proof),
      };
    }
    last = { results, reads: finalReads, order, outside };
  }
}
