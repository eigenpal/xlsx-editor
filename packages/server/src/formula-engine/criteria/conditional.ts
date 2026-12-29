/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The conditional counts and reductions of the formula engine: COUNTIF (ECMA-376 Part 1,
// 18.17.7.55), COUNTIFS (18.17.7.56), SUMIF (18.17.7.307), SUMIFS (18.17.7.308), AVERAGEIF
// (18.17.7.20), AVERAGEIFS (18.17.7.21), and the extensions MAXIFS and MINIFS. `criteria.ts`
// decides each match. The default function table does not hold these entries: a caller adds them.
//
// Arguments and shapes:
// - COUNTIFS takes range and criteria pairs only. Its subclause lists a leading count-range,
//   but each of its examples starts with a cell range and its criterion.
// - SUMIFS, AVERAGEIFS, MAXIFS, and MINIFS take the target range, then the pairs. A call with a
//   range and no criteria is not calculated.
// - Each range is a reference of one area. A union, an array, or a single value there is open.
// - Criteria ranges of different shapes are open: the subclauses state no result.
// - A target range of SUMIFS or AVERAGEIFS of another shape than the criteria ranges is open.
//   18.17.7.308 resizes it from its top-left cell, but its last example, SUMIFS(B2:D5,A2:A5,
//   "<>Emilio"), prints 768. The resized column gives 366, and all three columns give 586.
// - SUMIF and AVERAGEIF resize the target from its top-left cell to the shape of the cell range
//   (18.17.7.307, 18.17.7.20). The dependency graph records the written
//   reference only, so a resized target past that reference is open unless the caller sets
//   `readsBeyondReference` after the graph records the resized area.
// - An empty third argument of SUMIF and AVERAGEIF is not calculated: the subclauses state a
//   result for an omitted argument only.
//
// Values:
// - Arguments: the first unsupported argument, else the first error, stops the call, before
//   any cell is read. An error in place of a range is the error of a reference that cannot be
//   evaluated (18.17.3). An error criterion is open (`criteria.ts`), before any other error.
// - Each criteria range, then the target, is read in order: existing cells only, one step each,
//   and the first unsupported input stops the call. An empty position costs no read. COUNTIF
//   counts the empty positions of a range by arithmetic.
// - The calls of one pass share these reads (`shared-ranges.ts`) and the comparison of equal values
//   (`range-groups.ts`). A call visits the shorter of its target and its matches, in sheet order,
//   so a sum adds the same numbers in the same order with and without a shared scan.
// - A position counts when every criterion matches it. A definite failure of one criterion
//   wins over an open match of another, so an open case refuses only when it can change the
//   result.
// - Target cells: a number counts and an empty cell is skipped (18.17.7.20, 18.17.7.21). SUMIFS
//   reads TRUE as 1 and FALSE as 0 (18.17.7.308). Text, an error, and any other logical value
//   in a selected target cell are open. A sum that is not finite is #NUM! (18.17.5.4).
// - AVERAGEIF and AVERAGEIFS of no numbers are #DIV/0!. 18.17.7.20 and 18.17.7.21 leave the value
//   unspecified, so the engine gives the mean of no numbers that AVERAGE gives: a division by the
//   count 0 (18.17.3; `AverageIferrorValue` in `fixtures/calculated.json`).
// - MAXIFS and MINIFS have no subclause and no committed case. Each match uses every reading,
//   and no selected number is open.
// - An open case gives `function-not-calculated` with the function name, as the closed list of
//   design D7 holds no reason for a partial mode.
import {
  errorValue,
  numberResult,
  unsupported,
  type OperandValue,
  type Stop,
  type Unsupported,
} from '../../formula/formula-values';
import { MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import type { RunCounter } from '../engine-limits';
import type { AreaReader, StackValue } from '../evaluate';
import type { CellArea } from '../source';
import { eager, type ArgumentKind, type FunctionArg, type FunctionEntry } from '../functions/table';
import type { FunctionContext } from '../functions/table';
import {
  AVERAGEIF_RULES,
  AVERAGEIFS_RULES,
  COUNTIFS_RULES,
  EXTENSION_RULES,
  SILENT_RULES,
  parseCriterion,
  type CellRules,
  type CriteriaGap,
  type Criterion,
  type Open,
  type Outcome,
} from './criteria';
import { RangeGroups, type Candidates, type MatchList } from './range-groups';
import {
  SharedRanges,
  cellOf,
  lowerBound,
  type Area,
  type CriterionKey,
  type Range,
  type RangeView,
} from './shared-ranges';

/** Why a call is open, besides a match (`CriteriaGap`). */
export type CallGap =
  | CriteriaGap
  | 'argument-count'
  | 'range-shape'
  | 'target-shape'
  | 'resized-target'
  | 'target-value'
  | 'no-match';

/** How the arguments of one function are laid out. */
type Layout = 'pair' | 'pairs' | 'tail' | 'head';

/** What a function computes from the selected target cells. */
type Reduce = 'count' | 'sum' | 'average' | 'max' | 'min';

interface Spec {
  readonly name: string;
  readonly layout: Layout;
  readonly reduce: Reduce;
  readonly rules: CellRules;
  /** SUMIFS reads a logical target cell as 1 or 0 (18.17.7.308). */
  readonly logicalTarget: boolean;
}

/** The options of the entries. */
export interface CriteriaOptions {
  /**
   * Whether SUMIF and AVERAGEIF read a resized target past the written reference. Set it only
   * when the dependency graph records the resized area.
   */
  readonly readsBeyondReference?: boolean;
  /** Called with the gap of each open call, before the call refuses. For diagnostics only. */
  readonly onOpen?: (name: string, gap: CallGap) => void;
}

/** An open call, with its gap for diagnostics. */
interface OpenCall {
  readonly kind: 'open';
  readonly gap: CallGap;
}

const openCall = (gap: CallGap): OpenCall => ({ kind: 'open', gap });

/** The refusal of an open call (design D7). */
const refusal = (name: string): Unsupported => unsupported('function-not-calculated', name);

const rows = (a: CellArea) => a.bottom - a.top + 1;
const cols = (a: CellArea) => a.right - a.left + 1;
const sameShape = (a: CellArea, b: CellArea) => rows(a) === rows(b) && cols(a) === cols(b);

/** The range of an argument, or the gap when it is no reference of one area. */
function rangeOf(arg: StackValue): Range | OpenCall {
  if (arg.kind !== 'reference' || arg.areas.length !== 1) return openCall('range-shape');
  return { sheet: arg.sheet, area: arg.areas[0]! };
}

/** The first unsupported argument, else the first error. */
function firstStop(args: readonly FunctionArg[]): Stop | undefined {
  for (const a of args) if (a?.kind === 'unsupported') return a;
  for (const a of args) if (a?.kind === 'error') return a;
  return undefined;
}

/** The value of an argument where one value is expected: references are already scalar. */
function scalar(arg: StackValue): OperandValue | Open {
  if (arg.kind === 'reference' || arg.kind === 'array' || arg.kind === 'unsupported')
    return { kind: 'open', gap: 'criterion-text' };
  return arg;
}

/** The kind of each parameter of a layout (18.17.2.4): ranges take several values. */
function kindOf(layout: Layout): (index: number) => ArgumentKind {
  switch (layout) {
    case 'pair':
    case 'pairs':
      return (i) => (i % 2 === 0 ? 'many' : 'one');
    case 'tail':
      return (i) => (i === 1 ? 'one' : 'many');
    case 'head':
      return (i) => (i === 0 || i % 2 === 1 ? 'many' : 'one');
  }
}

/** The mean of numbers of any magnitude, as the aggregate group computes it. */
class Mean {
  sum = 0;
  count = 0;
  private large = 0;
  private small = 0;

  add(n: number): void {
    this.sum += n;
    this.count += 1;
    if (Math.abs(n) >= 2 ** 512) this.large += n / 2 ** 64;
    else this.small += n;
  }

  copy(): Mean {
    return Object.assign(new Mean(), this);
  }

  value(): number {
    if (Number.isFinite(this.sum)) return this.sum / this.count;
    return (this.large / this.count) * 2 ** 64 + this.small / this.count;
  }
}

/** An empty criterion has one meaning for each kind of rules. No value of a cell equals them. */
const EMPTY_CRITERION = { zero: Symbol('zero'), either: Symbol('either') };

/** What decides the parse of a criterion: its value, and the rules when it is empty. */
function criterionKey(value: OperandValue, rules: CellRules): CriterionKey {
  switch (value.kind) {
    case 'string':
      return value.text;
    case 'number':
    case 'boolean':
      return value.value;
    case 'empty':
      return EMPTY_CRITERION[rules.emptyCriterion];
    case 'error':
      // An error criterion has no parse to keep (`parseCriterion`).
      return Symbol(value.code);
  }
}

/** The work of one call, before the reduction. */
interface Plan {
  readonly criteria: readonly { readonly range: Range; readonly criterion: Criterion }[];
  /** The target range, or none for a count. */
  readonly target: Range | null;
}

/** The plan of a call, or what stops it. */
function planOf(
  spec: Spec,
  args: readonly FunctionArg[],
  context: FunctionContext,
  options: CriteriaOptions,
  shared: SharedRanges
): Plan | Stop | OpenCall {
  const stop = firstStop(args);
  if (stop?.kind === 'unsupported') return stop;
  const first = spec.layout === 'head' ? 1 : 0;
  // The criteria of each layout are every second argument after a range.
  if (args.some((a, i) => a?.kind === 'error' && i > first && (i - first) % 2 === 1))
    return openCall('criterion-error');
  if (stop) return stop;
  // SUMIF and AVERAGEIF take one pair and an optional target; the others take pairs only.
  const count = spec.layout === 'tail' ? 2 : args.length - first;
  if (count < 2 || count % 2 !== 0) return openCall('argument-count');
  const criteria: { range: Range; criterion: Criterion }[] = [];
  for (let i = first; i < first + count; i += 2) {
    const range = rangeOf(args[i]!);
    if ('kind' in range) return range;
    const value = scalar(args[i + 1]!);
    if (value.kind === 'open') return openCall(value.gap);
    const criterion = shared.criterion(criterionKey(value, spec.rules), context.counter, () =>
      parseCriterion(value, spec.rules, context.counter)
    );
    if ('kind' in criterion) return criterion.kind === 'open' ? openCall(criterion.gap) : criterion;
    criteria.push({ range, criterion });
  }
  const shape = criteria[0]!.range.area;
  for (const c of criteria) if (!sameShape(c.range.area, shape)) return openCall('range-shape');
  if (spec.reduce === 'count') return { criteria, target: null };
  if (spec.layout === 'head') {
    const target = rangeOf(args[0]!);
    if ('kind' in target) return target;
    if (!sameShape(target.area, shape)) return openCall('target-shape');
    return { criteria, target };
  }
  if (args.length < 3) return { criteria, target: criteria[0]!.range };
  const written = rangeOf(args[2]!);
  if ('kind' in written) return written;
  // 18.17.7.307, 18.17.7.20: the target starts at the top-left cell of the written range and
  // takes the shape of the cell range.
  const { top, left } = written.area;
  const bottom = top + rows(shape) - 1;
  const right = left + cols(shape) - 1;
  if (bottom >= MAX_ROWS || right >= MAX_COLS) return openCall('resized-target');
  const area: Area = { ...written.area, top, left, bottom, right };
  const inside = bottom <= written.area.bottom && right <= written.area.right;
  if (!inside && !options.readsBeyondReference) return openCall('resized-target');
  return { criteria, target: { sheet: written.sheet, area } };
}

/** One criterion of a call with the cells of its range. */
interface Test {
  readonly view: RangeView;
  readonly groups: RangeGroups;
  readonly list: MatchList;
  readonly part: Part;
}

/** The criteria of one call over one range. They read the same cell for a position. */
interface Part {
  readonly view: RangeView;
  readonly groups: RangeGroups;
  readonly lists: MatchList[];
  /** The last cell that a position gave, and whether the position has a value. */
  readonly cursor: Cursor;
}

/** Finds the cells of ascending positions in a view. */
class Cursor {
  #index: number;
  constructor(private readonly view: RangeView) {
    this.#index = view.low;
  }

  /**
   * The index of the cell at `offset` from the start of the range, or -1. With no gap since the
   * last position, the distance gives the index. Else each probe of the search is one step.
   */
  find(offset: number, counter: RunCounter): number {
    const { scan, from, low, high } = this.view;
    const { positions } = scan;
    const position = from + offset;
    if (low >= high) return -1;
    let start = this.#index;
    if (positions[start]! > position) start = low;
    const guess = Math.min(high - 1, start + Math.max(0, position - positions[start]!));
    const index =
      positions[guess] === position
        ? guess
        : lowerBound(positions, position, counter, start, guess + 1);
    this.#index = Math.min(index, high - 1);
    return index < high && positions[index] === position ? index : -1;
  }
}

/** A call reads up to this many new positions directly, before it looks for a shorter list. */
const FEW = 8;

/** A count over the positions before `next`, with no open position. */
interface CountProgress {
  readonly next: number;
  readonly count: number;
}

/** A reduction of the target cells before `next`. */
interface ReduceProgress {
  readonly next: number;
  readonly mean: Mean;
  readonly least: number;
  readonly most: number;
}

/** The result of a call: a value, or a gap, and the target cell that the call stopped at. */
interface Kept {
  /** Undefined when a target cell with no result stops the call. */
  readonly value: StackValue | OpenCall | undefined;
  /** The offset of the last target cell that the result depends on. All of them when absent. */
  readonly through?: number;
}

/** One call over the scans of a pass. */
class Call {
  readonly #tests: Test[] = [];
  readonly #parts: Part[] = [];

  constructor(
    private readonly spec: Spec,
    private readonly plan: Plan,
    private readonly shared: SharedRanges,
    private readonly reader: AreaReader,
    private readonly counter: RunCounter
  ) {}

  value(): StackValue | OpenCall {
    const { spec, plan, shared, reader, counter } = this;
    const views: RangeView[] = [];
    // Each criteria range is an input in full, or through its first cell with no result.
    for (const { range } of plan.criteria) {
      const view = shared.view(range, reader, counter);
      if (view.stop !== undefined) return this.#refuse(range, view);
      reader.observe(range.sheet, range.area);
      views.push(view);
    }
    const { target } = plan;
    const targetView = target ? shared.view(target, reader, counter) : undefined;
    const key: (string | number)[] = [spec.name];
    // The same starts and criteria with fewer rows can be a part of this call.
    const start: (string | number)[] = [spec.name];
    plan.criteria.forEach(({ criterion }, i) => {
      const view = views[i]!;
      const groups = (view.scan.groups ??= new RangeGroups(view.scan, shared));
      const list = groups.list(criterion, spec.rules, counter);
      let part = this.#parts.find((p) => p.view.scan === view.scan && p.view.from === view.from);
      if (!part) this.#parts.push((part = { view, groups, lists: [], cursor: new Cursor(view) }));
      part.lists.push(list);
      this.#tests.push({ view, groups, list, part });
      key.push(list.id, view.from, view.to);
      start.push(list.id, view.from);
    });
    if (targetView) {
      key.push(targetView.scan.id, targetView.from, targetView.stop ?? '');
      start.push(targetView.scan.id, targetView.from);
    }
    counter.step();
    const id = key.join(' ');
    let kept = shared.result(id) as Kept | undefined;
    if (!kept) {
      // Two ranges of a call can be parts of one scan, and a new number replaces its sorted list.
      // Group the cells of every range first, so each criterion reads the same groups.
      for (const { groups, view } of this.#tests) groups.grow(view.high, counter);
      for (const { groups, list } of this.#tests) groups.refresh(list, counter);
      const from = start.join(' ');
      kept = targetView ? this.#reduce(targetView, from) : { value: this.#count(from) };
      shared.keep(id, kept);
    }
    if (target && targetView) {
      if (kept.value === undefined) return this.#refuse(target, targetView);
      if (kept.through === undefined) reader.observe(target.sheet, target.area);
      else {
        const { row, col } = cellOf(targetView.scan, targetView.from + kept.through);
        reader.observe(target.sheet, target.area, row, col);
      }
    }
    return kept.value!;
  }

  #refuse(range: Range, view: RangeView): Unsupported {
    const { row, col } = cellOf(view.scan, view.stop!);
    return this.reader.refuse(range.sheet, range.area, row, col);
  }

  /**
   * Whether every criterion matches one position: false when one fails, else the first verdict
   * that stops, else true. One step for each criterion that the check reads. `sure` is a part
   * whose criteria all match there.
   */
  #matches(offset: number, sure?: Part): Outcome {
    const known = sure ? sure.lists.length : 0;
    this.counter.step(Math.max(1, this.#tests.length - known));
    this.shared.work.visits += 1;
    let first: Outcome | undefined;
    let part: Part | undefined;
    let index = -1;
    for (const test of this.#tests) {
      if (test.part === sure) continue;
      if (test.part !== part) {
        part = test.part;
        index = part.cursor.find(offset, this.counter);
      }
      const v = index < 0 ? test.list.empty : test.groups.verdict(test.list, index);
      if (v === false) return false;
      if (v !== true) first ??= v;
    }
    return first ?? true;
  }

  /** The verdict of a position with no value in any range. */
  #blank(): Outcome {
    let first: Outcome | undefined;
    for (const { list } of this.#tests) {
      if (list.empty === false) return false;
      if (list.empty !== true) first ??= list.empty;
    }
    return first ?? true;
  }

  /** The part with the fewest candidates, when an empty position of it can never match. */
  #driver(): { readonly part: Part; readonly found: Candidates } | undefined {
    let best: { part: Part; found: Candidates } | undefined;
    for (const part of this.#parts) {
      if (!part.lists.some((l) => l.empty === false)) continue;
      const found = part.groups.candidates(part.lists, part.view, this.counter);
      if (!best || found.size < best.found.size) best = { part, found };
    }
    return best;
  }

  /**
   * Visit the offset of each candidate from `next` in sheet order, until a visit gives `false`.
   * Without candidates, visit each cell of the part.
   */
  #each(
    part: Part,
    found: Candidates | undefined,
    next: number,
    visit: (offset: number, sure: Part | undefined) => boolean
  ): void {
    const { view, groups } = part;
    const merged = found && groups.merged(found, view, this.counter);
    const sure = merged && found.sure ? part : undefined;
    const { list, low, high } = merged ?? {
      list: view.scan.positions,
      low: view.low,
      high: view.high,
    };
    const start = next === 0 ? low : lowerBound(list, view.from + next, this.counter, low, high);
    for (let i = start; i < high; i += 1) if (!visit(list[i]! - view.from, sure)) return;
  }

  /** The count of the positions that every criterion matches. */
  #count(start: string): StackValue | OpenCall {
    const { counter, shared } = this;
    const area = this.plan.criteria[0]!.range.area;
    const cells = rows(area) * cols(area);
    const answer = (count: number) => numberResult(count);
    const stopped = (v: Outcome) =>
      typeof v === 'object' && v.kind === 'open' ? openCall(v.gap) : (v as Stop);
    const end = this.#tests[0]!.view.to - this.#tests[0]!.view.from;
    const last = shared.progress(start) as CountProgress | undefined;
    const progress = last && last.next <= end ? last : { next: 0, count: 0 };
    // A range that grew by a few rows adds their matches to the earlier count.
    const short =
      progress.next > 0
        ? this.#parts.find(
            ({ view, lists }) =>
              lists.some((l) => l.empty === false) &&
              (view.high - view.low <= FEW ||
                view.scan.positions[view.high - FEW - 1]! < view.from + progress.next)
          )
        : undefined;
    if (this.#tests.length === 1 && !short) {
      // One criterion: the size of each group, with no read of its positions.
      const { groups, list, view } = this.#tests[0]!;
      const { matched, open } = groups.measure(list, view, counter);
      if (open) return stopped(open.verdict);
      if (list.empty === false) shared.advance(start, { next: end, count: matched });
      const blank = cells - (view.high - view.low);
      if (blank === 0 || list.empty === false) return answer(matched);
      return list.empty === true ? answer(matched + blank) : stopped(list.empty);
    }
    let count = short ? progress.count : 0;
    const driver = short ? { part: short, found: undefined } : this.#driver();
    if (driver) {
      // An open position of an earlier range names the refusal, then the first in sheet order.
      let open: { range: number; verdict: Outcome } | undefined;
      this.#each(driver.part, driver.found, short ? progress.next : 0, (offset, sure) => {
        const v = this.#matches(offset, sure);
        if (v === true) count += 1;
        else if (v !== false) {
          const range = this.#rangeOf(offset);
          if (!open || range < open.range) open = { range, verdict: v };
          if (range === 0) return false;
        }
        return true;
      });
      if (open) return stopped(open.verdict);
      shared.advance(start, { next: end, count });
      return answer(count);
    }
    let filled = 0;
    for (let i = 0; i < this.#parts.length; i += 1) {
      const { view } = this.#parts[i]!;
      for (let at = view.low; at < view.high; at += 1) {
        const offset = view.scan.positions[at]! - view.from;
        // A position of an earlier range is already counted.
        counter.step(i);
        let seen = false;
        for (let j = 0; j < i && !seen; j += 1)
          seen = this.#parts[j]!.cursor.find(offset, counter) >= 0;
        if (seen) continue;
        filled += 1;
        const v = this.#matches(offset);
        if (v === true) count += 1;
        else if (v !== false) return stopped(v);
      }
    }
    if (cells === filled) return answer(count);
    const blank = this.#blank();
    if (blank === false) return answer(count);
    return blank === true ? answer(count + cells - filled) : stopped(blank);
  }

  /** The first range with a value at a position. */
  #rangeOf(offset: number): number {
    this.counter.step(this.#parts.length);
    return this.#parts.findIndex((p) => p.cursor.find(offset, this.counter) >= 0);
  }

  /** The reduction of the selected target cells, in sheet order. */
  #reduce(target: RangeView, start: string): Kept {
    const { spec, counter, shared } = this;
    const { scan, from, low, high, stop } = target;
    const last = shared.progress(start) as ReduceProgress | undefined;
    const progress = last && from + last.next <= target.to ? last : undefined;
    const next = progress?.next ?? 0;
    const mean = progress?.mean.copy() ?? new Mean();
    let least = progress?.least ?? Number.POSITIVE_INFINITY;
    let most = progress?.most ?? Number.NEGATIVE_INFINITY;
    let kept: Kept | undefined;
    const take = (index: number, offset: number, sure?: Part): boolean => {
      const v = this.#matches(offset, sure);
      if (v === false) return true;
      if (v !== true) {
        kept = { value: v.kind === 'open' ? openCall(v.gap) : v, through: offset };
        return false;
      }
      const value = scan.values[index]!;
      let n: number;
      if (typeof value === 'number') n = value;
      else if (typeof value === 'boolean' && spec.logicalTarget) n = value ? 1 : 0;
      else {
        kept = { value: openCall('target-value'), through: offset };
        return false;
      }
      mean.add(n);
      if (n < least) least = n;
      if (n > most) most = n;
      return true;
    };
    // Read the shorter side: the target cells, or the candidates of one criteria range.
    const first = next === 0 ? low : lowerBound(scan.positions, from + next, counter, low, high);
    const driver = high - first > FEW ? this.#driver() : undefined;
    if (driver && driver.found.size < high - first) {
      const cursor = new Cursor(target);
      const end = (stop ?? target.to) - from;
      this.#each(driver.part, driver.found, next, (offset, sure) => {
        if (offset >= end) return false;
        const index = cursor.find(offset, counter);
        // An empty target cell adds nothing and is ignored (18.17.7.20, 18.17.7.21).
        return index < 0 || take(index, offset, sure);
      });
    } else for (let i = first; i < high; i += 1) if (!take(i, scan.positions[i]! - from)) break;
    if (kept) return kept;
    if (stop !== undefined) return { value: undefined };
    shared.advance(start, { next: target.to - from, mean, least, most });
    switch (spec.reduce) {
      case 'sum':
        return { value: numberResult(mean.sum) };
      case 'average':
        return { value: mean.count === 0 ? errorValue('#DIV/0!') : numberResult(mean.value()) };
      case 'max':
        return { value: mean.count === 0 ? openCall('no-match') : numberResult(most) };
      case 'min':
        return { value: mean.count === 0 ? openCall('no-match') : numberResult(least) };
      case 'count':
        return { value: numberResult(mean.count) };
    }
  }
}

/**
 * The value of one call, or the gap of an open call. Exported for the tests, which check the
 * gap that a refusal comes from.
 */
export function conditionalValue(
  spec: Spec,
  args: readonly FunctionArg[],
  context: FunctionContext,
  options: CriteriaOptions = {}
): StackValue | OpenCall {
  // A call outside a pass shares its scans with its own ranges only.
  const shared = context.shared ?? new SharedRanges();
  shared.begin();
  const plan = planOf(spec, args, context, options, shared);
  if ('kind' in plan) return plan;
  const reader = context.references?.areas;
  if (!reader) return refusal(spec.name);
  return new Call(spec, plan, shared, reader, context.counter).value();
}

/** The specification of each function, by folded name. */
export const CRITERIA_SPECS: ReadonlyMap<string, Spec> = new Map<string, Spec>(
  (
    [
      ['COUNTIF', 'pair', 'count', SILENT_RULES, false],
      ['COUNTIFS', 'pairs', 'count', COUNTIFS_RULES, false],
      ['SUMIF', 'tail', 'sum', SILENT_RULES, false],
      ['SUMIFS', 'head', 'sum', SILENT_RULES, true],
      ['AVERAGEIF', 'tail', 'average', AVERAGEIF_RULES, false],
      ['AVERAGEIFS', 'head', 'average', AVERAGEIFS_RULES, false],
      ['MAXIFS', 'head', 'max', EXTENSION_RULES, false],
      ['MINIFS', 'head', 'min', EXTENSION_RULES, false],
    ] as const
  ).map(([name, layout, reduce, rules, logicalTarget]) => [
    name,
    { name, layout, reduce, rules, logicalTarget },
  ])
);

/** The argument counts of a layout: a pair, pairs, a range and criteria with a target. */
const COUNTS: Record<Layout, readonly [number, number]> = {
  pair: [2, 2],
  pairs: [2, Number.POSITIVE_INFINITY],
  tail: [2, 3],
  head: [3, Number.POSITIVE_INFINITY],
};

/** The function entries of the conditional group, by folded name. */
export function criteriaFunctions(
  options: CriteriaOptions = {}
): ReadonlyMap<string, FunctionEntry> {
  const entries = new Map<string, FunctionEntry>();
  for (const spec of CRITERIA_SPECS.values()) {
    const [min, max] = COUNTS[spec.layout];
    const entry = eager(min, max, kindOf(spec.layout), (args, context) => {
      const value = conditionalValue(spec, args, context, options);
      if (value.kind !== 'open') return value;
      options.onOpen?.(spec.name, value.gap);
      return refusal(spec.name);
    });
    entries.set(spec.name, entry);
  }
  return entries;
}
