// The workloads of the formula engine bench (design D6 of the change `workbook-formulas`, task
// 7.1): one for each cap of `engine-limits.ts`, and one for each kind of run step. Each workload
// is a lazy synthetic source (`source.ts`) with an oracle: the exact units that it charges to
// each cap, in closed form, and the results that a done pass must give.
//
// This module only makes workloads and passes them through the real paths, `buildFormulaGraph`
// and `runFormulas`. It sets no time, starts no process, and enforces no CPU or memory limit:
// the launcher of task 7.1 runs it at the caps inside the verified worker boundary. The tests run
// it at development sizes only (`DEV_BOUNDS`).
//
// The closed forms follow the charges of design D6 ("Build", "Order", "Runs", "Caps"):
//
// - Build: one `formula-cells` unit for each formula cell, its text length in
//   `build-code-units`, and in `graph-references` one unit for each input area, the inner nodes
//   of each interval list, and in the full order one unit for each formula visit, reader entry,
//   initial queue entry, ordered cell, and edge.
// - Run (`run-steps`): `reachFormulas` counts each dirty cell, each reader entry and each node of
//   an interval index that a lookup reads, each ordered cell, and each edge; the evaluator
//   counts each node, each area and each cell position that a range read examines, each cell
//   read, and each text code unit read, written, or compared. `text-code-units` counts the text
//   result of each cell.
//
// Units and tails. A workload is made for an exact count of the units of its own cap
// (`calcWorkloadAt`): whole repeated items (`full`) and a tail of at most two cells that supplies
// the rest. So every count from the minimum of a kind up is reachable, and a workload at a cap
// charges its last unit, whatever the cap value of a target profile is. The tail of each kind:
//
// - `build-code-units`: one formula of the remaining length: `1+...+1`, or `11+1+...+1`.
// - `graph-references`: the last one or two rows hold fewer value references.
// - `step-nodes`: one formula of the remaining nodes (a prefix `-` gives an even count), or for a
//   remainder of 1 or 2, two formulas in place of the last whole one.
// - `step-range-cells`: a last row of fewer than 16 value cells in the area.
// - `step-graph-entries`: dirty value cells in column B, 2 steps each, and the dirty formula C1, 1.
// - `step-text-units`: a comparison of a second text, and a formula `1` for an even remainder.
// - `text-code-units`: a reference to a second, shorter text.
//
// Admission. `admitCalcUnits` checks a count against every cap of a profile and against the
// sheet, from the closed forms only, before any construction. The construction makes each
// formula text once (`source.ts`, fixed texts), so a timed pass builds no input.
//
// The oracle of a workload comes from its kind and its units only, never from its source: the
// place, node count and input areas of each formula of a build, the answer of each cell of a
// run, and the exact units of every cap (`calcCounts`). So a changed source (`calcMutations`)
// fails the check of a done pass or moves a boundary.
import { formatCellRef, MAX_COLS, MAX_ROWS } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue } from '../../../packages/server/src/formula/formula-values.ts';
import {
  ENGINE_CAPS,
  resolveEngineLimits,
  type EngineCap,
  type EngineLimits,
} from '../../../packages/server/src/formula-engine/engine-limits.ts';
import {
  buildFormulaGraph,
  type FormulaGraph,
} from '../../../packages/server/src/formula-engine/graph.ts';
import { runFormulas } from '../../../packages/server/src/formula-engine/run.ts';
import type {
  CellArea,
  CellRef,
  CellSource,
} from '../../../packages/server/src/formula-engine/source.ts';
import { blockText, isFormulaBlock, SHEET, syntheticSource, type Block } from './source.ts';
import {
  column,
  SPECS,
  type CalcMutation,
  type CalcPlan,
  type CalcTotals,
  type CalcWorkloadKind,
  type Counts,
  type Extent,
  type Spec,
} from './workload-specs.ts';

export {
  BUILD_TEXT_UNITS,
  CALC_WORKLOAD_KINDS,
  digitSum,
  ENTRY_READERS,
  GRAPH_VALUE_REFERENCES,
  NODE_ONES,
  RANGE_COLUMNS,
  TAILS,
  TEXT_UNITS,
} from './workload-specs.ts';
export type { CalcMutation, CalcPlan, CalcTotals, CalcWorkloadKind } from './workload-specs.ts';

export interface CalcWorkload {
  readonly kind: CalcWorkloadKind;
  /** The whole repeated items: `plan.full`. */
  readonly size: number;
  /** The layout that the oracle reads. */
  readonly plan: CalcPlan;
  /** `buildFormulaGraph`, or `runFormulas` with `dirty`. */
  readonly phase: 'build' | 'run';
  /** The cap that the workload loads. */
  readonly cap: EngineCap;
  /** The field of `EngineLimits` of `cap`. */
  readonly field: keyof EngineLimits;
  readonly source: CellSource;
  /** The dirty cells of a run, as a new iterable on each call. */
  readonly dirty: () => Iterable<CellRef>;
  /** The oracle: the exact units that a pass charges to `cap`; `plan.units`. */
  readonly expected: number;
  readonly totals: CalcTotals;
}

/** The fixed `now` of a run (18.17.4.1). No workload calls NOW or TODAY. */
export const CALC_NOW = 46375.5;

/** The development bounds of task 7.1: no case above them outside the gated runs at the caps. */
export const DEV_BOUNDS = { formulas: 1000, codeUnits: 8000, bytes: 256 * 1024 } as const;

/** Why a count of units has no workload (`admitCalcUnits`). Fixed codes. */
export type CalcRefusal = 'kind-unknown' | 'units-invalid' | 'below-minimum' | 'cap' | 'sheet';

export type CalcAdmission =
  | {
      readonly ok: true;
      readonly plan: CalcPlan;
      readonly counts: Counts;
      readonly totals: CalcTotals;
      readonly extent: Extent;
    }
  | { readonly ok: false; readonly reason: CalcRefusal; readonly cap?: EngineCap };

const specOf = (kind: CalcWorkloadKind): Spec | undefined =>
  Object.hasOwn(SPECS, kind) ? SPECS[kind] : undefined;

/** The plan of `units`, or a refusal: arithmetic only. */
function planOf(
  kind: CalcWorkloadKind,
  units: number
): CalcPlan | { readonly refused: CalcRefusal } {
  const spec = specOf(kind);
  if (!spec) return { refused: 'kind-unknown' };
  if (!Number.isSafeInteger(units) || units < 1) return { refused: 'units-invalid' };
  if (units < spec.min) return { refused: 'below-minimum' };
  const { full, tail } = spec.plan(units);
  return Object.freeze({ kind, units, full, tail: Object.freeze(tail) });
}

/** The smallest units of a kind. Every count from here up has a workload. */
export const calcMinUnits = (kind: CalcWorkloadKind): number => SPECS[kind].min;

/**
 * Whether `units` of the cap of `kind` have a workload within the caps of `limits` (each field
 * resolved as the engine resolves it, `resolveEngineLimits`) and within the sheet: its plan, and
 * the units of every cap, the generated input and the extent, all in closed form. It makes no
 * source and no formula text. The own cap is checked first, then the others in the order of
 * `ENGINE_CAPS`.
 */
export function admitCalcUnits(
  kind: CalcWorkloadKind,
  units: number,
  limits?: Partial<EngineLimits>
): CalcAdmission {
  const plan = planOf(kind, units);
  if ('refused' in plan) return { ok: false, reason: plan.refused };
  const spec = SPECS[kind];
  const c = spec.counts(plan);
  const resolved = resolveEngineLimits(limits);
  const own = ENGINE_CAPS.get(spec.field)!.cap;
  if (c[own] !== units) throw new Error(`${kind} at ${units}: the plan charges ${c[own]}`);
  const order = [spec.field, ...[...ENGINE_CAPS.keys()].filter((f) => f !== spec.field)];
  for (const field of order) {
    const cap = ENGINE_CAPS.get(field)!.cap;
    if (c[cap] > resolved[field]) return { ok: false, reason: 'cap', cap };
  }
  const extent = spec.extent(plan);
  if (extent.lastRow >= MAX_ROWS || extent.lastCol >= MAX_COLS)
    return { ok: false, reason: 'sheet' };
  return { ok: true, plan, counts: c, totals: spec.totals(plan), extent };
}

/** The admission of `units`, or a throw with its fixed code. */
function admitted(kind: CalcWorkloadKind, units: number, limits?: Partial<EngineLimits>) {
  const a = admitCalcUnits(kind, units, limits);
  if (!a.ok) throw new Error(`refused ${kind} at ${units}: ${a.reason}${a.cap ? ` ${a.cap}` : ''}`);
  return a;
}

/**
 * The units of `kind` at its cap in `limits`: the resolved value of its own field, so the
 * workload charges the last unit of the cap and one more unit reaches it. Throws when another
 * cap of the same profile or the sheet refuses that count (`admitCalcUnits`).
 */
export function calcUnitsAtCap(kind: CalcWorkloadKind, limits?: Partial<EngineLimits>): number {
  const spec = specOf(kind);
  if (!spec) throw new Error(`no workload ${String(kind)}`);
  const units = resolveEngineLimits(limits)[spec.field];
  admitted(kind, units, limits);
  return units;
}

/** The units of every cap of `units` of `kind`, in closed form; throws when refused. */
export const calcCountsAt = (kind: CalcWorkloadKind, units: number): Counts =>
  admitted(kind, units).counts;
/** The generated input of `units` of `kind`, in closed form; throws when refused. */
export const calcTotalsAt = (kind: CalcWorkloadKind, units: number): CalcTotals =>
  admitted(kind, units).totals;
/** The formula cells and the last row and column of `units` of `kind`, in closed form. */
export const calcExtentAt = (kind: CalcWorkloadKind, units: number): Extent =>
  admitted(kind, units).extent;
/** The results that a done pass of `units` of `kind` gives and the oracle checks. */
export const calcResultsAt = (kind: CalcWorkloadKind, units: number): number =>
  admitted(kind, units).extent.formulas;

/** The totals of the blocks and the dirty cells of a changed workload. */
function totalsOf(blocks: readonly Block[], dirty: number): CalcTotals {
  let formulas = 0;
  let codeUnits = 0;
  let valueCells = 0;
  let numbers = 0;
  for (const block of blocks) {
    const cells = block.rows * block.cols;
    if (!isFormulaBlock(block)) {
      valueCells += cells;
      if (block.value!.kind === 'string') codeUnits += cells * block.value!.text.length;
      else numbers += cells;
      continue;
    }
    formulas += cells;
    if (block.text !== undefined) codeUnits += cells * block.text.length;
    else
      for (let row = block.top; row < block.top + block.rows; row += 1)
        for (let col = block.left; col < block.left + block.cols; col += 1)
          codeUnits += blockText(block, row, col).length;
  }
  return { formulas, codeUnits, valueCells, dirty, bytes: codeUnits + 8 * (numbers + dirty) };
}

/** A workload of `plan` over `blocks`, with the oracle of `plan`. */
function workloadOf(
  plan: CalcPlan,
  blocks: readonly Block[],
  dirtyOf?: () => Iterable<CellRef>,
  closed?: CalcTotals
): CalcWorkload {
  const spec = SPECS[plan.kind];
  const source = syntheticSource(blocks);
  const dirty = spec.phase === 'build' ? () => [] : (dirtyOf ?? (() => source.formulas()));
  let total = closed;
  if (!total) {
    let count = 0;
    for (const _ of dirty()) count += 1;
    total = totalsOf(blocks, count);
  }
  return {
    kind: plan.kind,
    size: plan.full,
    plan,
    phase: spec.phase,
    cap: ENGINE_CAPS.get(spec.field)!.cap,
    field: spec.field,
    source,
    dirty,
    expected: plan.units,
    totals: total,
  };
}

/** The workload of a plan: its source, with each formula text made once, and its dirty cells. */
function construct(plan: CalcPlan): CalcWorkload {
  const spec = SPECS[plan.kind];
  return workloadOf(
    plan,
    spec.blocks(plan),
    spec.dirty && (() => spec.dirty!(plan)),
    spec.totals(plan)
  );
}

/**
 * The workload of `kind` that charges exactly `units` to its cap: `expected === units`. It checks
 * the admission against `limits` first (`admitCalcUnits`) and throws on a refusal, before it makes
 * any source. It reads nothing and runs nothing.
 */
export function calcWorkloadAt(
  kind: CalcWorkloadKind,
  units: number,
  limits?: Partial<EngineLimits>
): CalcWorkload {
  return construct(admitted(kind, units, limits).plan);
}

/**
 * The workload of `kind` of `size` whole items and no tail: `calcWorkloadAt` of
 * `per * size + base` units. It checks no cap, so a test can make a workload past one.
 */
export function calcWorkload(kind: CalcWorkloadKind, size: number): CalcWorkload {
  const spec = specOf(kind);
  if (!spec) throw new Error(`no workload ${String(kind)}`);
  if (!Number.isSafeInteger(size) || size < 1) throw new Error(`size ${size}`);
  const plan = planOf(kind, spec.per * size + spec.base);
  if ('refused' in plan || plan.full !== size || plan.tail.length > 0)
    throw new Error(`size ${size}`);
  return construct(plan);
}

/** The units of `kind` that one more whole item adds. */
export const unitsPerSize = (kind: CalcWorkloadKind): number => SPECS[kind].per;

/** The units of `size` whole items and no tail: `per * size + base`. */
export const calcExpected = (kind: CalcWorkloadKind, size: number): number =>
  SPECS[kind].per * size + SPECS[kind].base;

/**
 * The closed-form extent of `size` whole items, with no generation: its formula cells, and the
 * last row and column that it uses (0-based).
 */
export function calcExtent(kind: CalcWorkloadKind, size: number): Extent {
  const spec = SPECS[kind];
  return spec.extent(
    Object.freeze({ kind, units: calcExpected(kind, size), full: size, tail: [] })
  );
}

/**
 * The exact units of every cap that one pass of `w` charges, from its plan, in closed form: a
 * build charges `formula-cells`, `build-code-units`, and `graph-references`; a run charges those
 * of its build, `run-steps`, and `text-code-units`. A cap that the pass does not charge is 0.
 * `calcCounts(w)[w.cap]` is `w.expected`.
 */
export const calcCounts = (w: CalcWorkload): Counts => SPECS[w.plan.kind].counts(w.plan);

/**
 * The answer of each cell of a done run of `w`, by the text of `formatCellRef`, as the results
 * of `runFormulas` give them: every formula cell of the workload. Empty for a build.
 */
export function calcAnswers(w: CalcWorkload): ReadonlyMap<string, CalculatedValue> {
  const spec = SPECS[w.plan.kind];
  const answers = new Map<string, CalculatedValue>();
  if (spec.phase === 'build') return answers;
  for (const { row, col, answer } of spec.oracle(w.plan))
    answers.set(formatCellRef({ row, col }), answer!);
  return answers;
}

/**
 * The largest count of whole items whose units are at most `cap`; 0 when even one item passes
 * it. It runs nothing. A workload at a cap uses `calcUnitsAtCap` and a tail instead.
 */
export function sizeAtCap(kind: CalcWorkloadKind, cap: number): number {
  const { per, base } = SPECS[kind];
  if (!Number.isSafeInteger(cap) || cap < 1) throw new Error(`cap ${cap}`);
  const size = Math.floor((cap - base) / per);
  return size >= 1 ? size : 0;
}

/** Throws when generated input passes `DEV_BOUNDS`. */
function checkDevBounds(name: string, t: CalcTotals): void {
  if (
    t.formulas > DEV_BOUNDS.formulas ||
    t.codeUnits > DEV_BOUNDS.codeUnits ||
    t.bytes > DEV_BOUNDS.bytes
  )
    throw new Error(`${name}: ${t.formulas} formulas, ${t.codeUnits} code units, ${t.bytes} bytes`);
}

/** Throws when a workload passes `DEV_BOUNDS`. */
export function assertDevBounds(w: CalcWorkload): void {
  checkDevBounds(`${w.kind} at ${w.size}`, w.totals);
}

/** Throws when `units` of `kind` would pass `DEV_BOUNDS`, before any construction. */
export function assertDevUnits(kind: CalcWorkloadKind, units: number): void {
  checkDevBounds(`${kind} at ${units} units`, calcTotalsAt(kind, units));
}

export type CalcOutcome =
  | { readonly status: 'done'; readonly checked: true }
  | { readonly status: 'limit'; readonly cap: EngineCap };

const sameArea = (a: CellArea, b: CellArea) =>
  a.top === b.top && a.left === b.left && a.bottom === b.bottom && a.right === b.right;

/**
 * The difference of a built graph from the oracle of `w`, or undefined: each formula at its
 * place, in sheet order, with its node count and input areas, and its place in the order; the
 * reference count.
 */
function graphDifference(w: CalcWorkload, graph: FormulaGraph): string | undefined {
  const spec = SPECS[w.plan.kind];
  let id = 0;
  let references = 0;
  for (const { row, col, shape } of spec.oracle(w.plan)) {
    const formula = graph.formulas[id];
    const at = `formula ${id}`;
    if (!formula) return `${graph.formulas.length} formulas`;
    if (formula.ref.sheet !== SHEET || formula.ref.row !== row || formula.ref.col !== col)
      return `${at} is at ${formatCellRef(formula.ref)}, not ${formatCellRef({ row, col })}`;
    if (formula.tree?.nodes.length !== shape!.nodes)
      return `${at} has ${formula.tree?.nodes.length ?? 'no'} nodes, not ${shape!.nodes}`;
    const areas = formula.inputs.flatMap((input) =>
      input.sheet === SHEET ? input.areas : [{ top: -1, left: -1, bottom: -1, right: -1 }]
    );
    if (
      areas.length !== shape!.inputs.length ||
      areas.some((a, i) => !sameArea(a, shape!.inputs[i]!))
    )
      return `${at} has other input areas`;
    references += areas.length;
    if (graph.rank[id] !== id) return `${at} has the place ${graph.rank[id]}`;
    id += 1;
  }
  if (graph.formulas.length !== id) return `${graph.formulas.length} formulas`;
  if (graph.references !== references) return `${graph.references} references`;
  return undefined;
}

const sameValue = (a: CalculatedValue, b: CalculatedValue) =>
  JSON.stringify(a) === JSON.stringify(b);

/**
 * One pass through the real path: `buildFormulaGraph`, or `runFormulas` with the dirty cells
 * and `CALC_NOW`, with the given lowered `limits` (every other cap at its `MAX_*` constant). A
 * done pass checks the graph, or each result by its cell, against the oracle of the plan of `w`,
 * and throws on a difference.
 */
export function passCalcWorkload(w: CalcWorkload, limits?: Partial<EngineLimits>): CalcOutcome {
  if (w.phase === 'build') {
    const built = buildFormulaGraph(w.source, limits);
    if (built.status !== 'done') return built;
    const wrong = graphDifference(w, built.graph);
    if (wrong) throw new Error(`${w.kind} at ${w.size}: ${wrong}`);
    return { status: 'done', checked: true };
  }
  const run = runFormulas(w.source, w.dirty(), { now: CALC_NOW, ...(limits ? { limits } : {}) });
  if (run.status !== 'done') return run;
  const answers = calcAnswers(w);
  let count = 0;
  for (const [sheet, cells] of run.results)
    for (const [ref, result] of cells) {
      count += 1;
      const answer = sheet === SHEET ? answers.get(ref) : undefined;
      const wrong =
        answer === undefined
          ? 'no such cell in the oracle'
          : result.kind === 'unsupported'
            ? `${result.reason} ${result.subject ?? ''}`
            : sameValue(result, answer)
              ? undefined
              : `${JSON.stringify(result)}, not ${JSON.stringify(answer)}`;
      if (wrong) throw new Error(`${w.kind} at ${w.size}, ${ref}: ${wrong}`);
    }
  if (count !== answers.size)
    throw new Error(`${w.kind} at ${w.size}: ${count} results, not ${answers.size}`);
  return { status: 'done', checked: true };
}

/** `passCalcWorkload` with one lowered limit, `limits[w.field] = limit`, or none. */
export function runCalcWorkload(w: CalcWorkload, limit?: number): CalcOutcome {
  return passCalcWorkload(w, limit === undefined ? undefined : { [w.field]: limit });
}

/**
 * The boundary control of a workload: the pass at `expected` charges its last unit and is done
 * and checked; the pass at `expected - 1` reaches `w.cap` on that unit.
 */
export function boundaryControl(w: CalcWorkload): {
  readonly last: CalcOutcome;
  readonly past: CalcOutcome;
} {
  return { last: runCalcWorkload(w, w.expected), past: runCalcWorkload(w, w.expected - 1) };
}

/**
 * Whether the oracle accepts `w`: the pass at `expected` is done and checked, the pass at
 * `expected - 1` reaches `w.cap`, and neither throws.
 */
export function oracleAccepts(w: CalcWorkload): boolean {
  try {
    const { last, past } = boundaryControl(w);
    return last.status === 'done' && past.status === 'limit' && past.cap === w.cap;
  } catch {
    return false;
  }
}

/**
 * A string literal of the length of `text`: `"aaa"`. A text of one code unit has no literal of
 * its length and stays; a workload has other texts that change.
 */
const literalOf = (text: string) => (text.length >= 2 ? `"${'a'.repeat(text.length - 2)}"` : text);

/** A formula block with each text changed by `change`, at the same place. */
function mapTexts(b: Block, change: (text: string) => string): Block {
  const { formula, text, texts, ...place } = b;
  if (text !== undefined) return { ...place, text: change(text) };
  if (texts !== undefined) return { ...place, texts: texts.map(change) };
  return { ...place, formula: (row, col) => change(formula!(row, col)) };
}

/**
 * The changes of `w` that change what it loads, each a workload with the oracle of `w` (its
 * plan and `expected`) over a changed source. The oracle must reject each one (`oracleAccepts`
 * false):
 *
 * - `extra-formula`: one more formula cell, with the text of the first, right of the others.
 * - `shifted-formulas`: each formula cell one row down, with its own text.
 * - `substituted-text`: each formula text of 2 or more code units a string literal of the same
 *   length.
 * - `changed-value`: each value cell 2 for 1, or its text one code unit longer.
 * - `missing-dirty`: a run without its last dirty cell.
 */
export function calcMutations(
  w: CalcWorkload
): readonly { readonly mutation: CalcMutation; readonly workload: CalcWorkload }[] {
  const spec = SPECS[w.plan.kind];
  const plan = w.plan;
  const blocks = spec.blocks(plan);
  const lastCol = Math.max(...blocks.map((b) => b.left + b.cols - 1));
  const original = spec.dirty ? () => spec.dirty!(plan) : undefined;
  const changed = (mutation: CalcMutation): CalcWorkload => {
    switch (mutation) {
      case 'extra-formula': {
        const first = blocks.find(isFormulaBlock)!;
        const text = blockText(first, first.top, first.left);
        return workloadOf(plan, [...blocks, column(lastCol + 2, 0, 1, text)], original);
      }
      case 'shifted-formulas':
        return workloadOf(
          plan,
          blocks.map((b) => (isFormulaBlock(b) ? { ...b, top: b.top + 1 } : b)),
          original
        );
      case 'substituted-text':
        return workloadOf(
          plan,
          blocks.map((b) => (isFormulaBlock(b) ? mapTexts(b, literalOf) : b)),
          original
        );
      case 'changed-value':
        return workloadOf(
          plan,
          blocks.map((b): Block => {
            if (isFormulaBlock(b)) return b;
            const value = b.value!;
            return {
              ...b,
              value:
                value.kind === 'string'
                  ? { kind: 'string', text: `${value.text}a` }
                  : { kind: 'number', value: 2 },
            };
          }),
          original
        );
      case 'missing-dirty': {
        const all = [...(original ? original() : syntheticSource(blocks).formulas())];
        return workloadOf(plan, blocks, () => all.slice(0, -1));
      }
    }
  };
  return spec.mutations.map((mutation) => ({ mutation, workload: changed(mutation) }));
}
