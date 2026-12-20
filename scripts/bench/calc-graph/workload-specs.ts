// The kinds of the formula engine bench workloads (design D6 of the change `workbook-formulas`,
// task 7.1): for each kind, its layout for an exact count of units (whole items and a tail), its
// closed forms of every cap, the generated input and the extent, its source blocks with each
// formula text made once, and its oracle. Development-only. `workloads.ts` checks a count
// against a profile of caps with these closed forms before it makes any source, and passes the
// workloads through the engine. The charges that each closed form follows are listed there.
import type { CalculatedValue } from '../../../packages/server/src/formula/formula-values.ts';
import type {
  EngineCap,
  EngineLimits,
} from '../../../packages/server/src/formula-engine/engine-limits.ts';
import type { CellArea, CellRef } from '../../../packages/server/src/formula-engine/source.ts';
import { cellName, SHEET, type Block } from './source.ts';

/** One workload for each D6 cap, and one for each kind of run step. */
export type CalcWorkloadKind =
  | 'formula-cells'
  | 'build-code-units'
  | 'graph-references'
  | 'step-nodes'
  | 'step-range-cells'
  | 'step-graph-entries'
  | 'step-text-units'
  | 'text-code-units';

export const CALC_WORKLOAD_KINDS: readonly CalcWorkloadKind[] = [
  'formula-cells',
  'build-code-units',
  'graph-references',
  'step-nodes',
  'step-range-cells',
  'step-graph-entries',
  'step-text-units',
  'text-code-units',
];

/** The generated input of a workload, for the development bounds. */
export interface CalcTotals {
  /** Formula cells. */
  readonly formulas: number;
  /** Code units of the formula texts and the text values. */
  readonly codeUnits: number;
  /** Value cells that a range read can examine. */
  readonly valueCells: number;
  /** Dirty cells of a run: the formula cells for a full run; 0 for a build. */
  readonly dirty: number;
  /**
   * The size of the input as text: the formula texts and text values as UTF-8 (all ASCII), and
   * 8 bytes for each number cell and each dirty cell.
   */
  readonly bytes: number;
}

/**
 * The layout of a workload, from its kind and units only: `full` whole repeated items (rows, or
 * dirty cells of `step-graph-entries`), and the tail values of the kind (`TAILS`). An empty tail
 * means that `units` is a whole number of steps of the kind.
 */
export interface CalcPlan {
  readonly kind: CalcWorkloadKind;
  readonly units: number;
  readonly full: number;
  readonly tail: readonly number[];
}

/** Units of one `build-code-units` formula: `1+1+...+1` with 501 ones. */
export const BUILD_TEXT_UNITS = 1001;
/** Value references of one `graph-references` formula, besides the one to the formula above. */
export const GRAPH_VALUE_REFERENCES = 40;
/** Ones of one `step-nodes` formula: `1+1+...+1`, 2 * 64 - 1 nodes. */
export const NODE_ONES = 64;
/** Columns of the area of `step-range-cells`. */
export const RANGE_COLUMNS = 16;
/** Formulas of `step-graph-entries`, each a reader of the whole column A. */
export const ENTRY_READERS = 64;
/** Code units of the text value of `step-text-units` and `text-code-units`. */
export const TEXT_UNITS = 1000;

/**
 * The meaning of `CalcPlan.tail` for each kind. The tests and the launcher read it only as
 * evidence; the oracle reads the plan.
 */
export const TAILS: Readonly<Record<CalcWorkloadKind, string>> = Object.freeze({
  'formula-cells': 'none',
  'build-code-units': '[code units of one last formula]',
  'graph-references': '[value references of each row after the whole rows]',
  'step-nodes': '[nodes of each formula after the whole formulas]',
  'step-range-cells': '[value cells of a last partial row]',
  'step-graph-entries': '[dirty value cells in column B, dirty formula C1 (0 or 1)]',
  'step-text-units': '[code units of the second text, formula `1` (absent or 1)]',
  'text-code-units': '[code units of the second text]',
});

/** The node count and input areas of one formula, in the order of its text (design D6). */
export interface Shape {
  readonly nodes: number;
  readonly inputs: readonly CellArea[];
}

/** One formula cell of the oracle, in sheet order: a shape for a build, an answer for a run. */
export interface OracleCell {
  readonly row: number;
  readonly col: number;
  readonly shape?: Shape;
  readonly answer?: CalculatedValue;
}

export type Counts = Readonly<Record<EngineCap, number>>;
export type Extent = {
  readonly formulas: number;
  readonly lastRow: number;
  readonly lastCol: number;
};

/** A change of a workload source that the oracle must reject (`calcMutations`). */
export type CalcMutation =
  'extra-formula' | 'shifted-formulas' | 'substituted-text' | 'changed-value' | 'missing-dirty';

/** The shape of each kind: its layout, its closed forms, its source, and its oracle. */
export interface Spec {
  readonly phase: 'build' | 'run';
  readonly field: keyof EngineLimits;
  /** A whole step: `units = per * full + base` when the tail is empty. */
  readonly per: number;
  readonly base: number;
  /** The smallest units of the kind. Every count from here up has a plan. */
  readonly min: number;
  /** The layout of `units`, at least `min`. Arithmetic only. */
  readonly plan: (units: number) => { full: number; tail: number[] };
  /** The units of every cap, the generated input, and the extent. Arithmetic only. */
  readonly counts: (p: CalcPlan) => Counts;
  readonly totals: (p: CalcPlan) => CalcTotals;
  readonly extent: (p: CalcPlan) => Extent;
  /** The blocks, with each formula text made once. */
  readonly blocks: (p: CalcPlan) => Block[];
  /** The dirty cells of an incremental run; the formula cells when absent (a full run). */
  readonly dirty?: (p: CalcPlan) => Iterable<CellRef>;
  /** Each formula cell in sheet order. Every formula cell of a run workload is reached. */
  readonly oracle: (p: CalcPlan) => Iterable<OracleCell>;
  /** The mutations that change what this kind loads. */
  readonly mutations: readonly CalcMutation[];
}

/** `1+1+...+1` with `count` ones: 2 * count - 1 code units and nodes. */
const ones = (count: number) => `1${'+1'.repeat(count - 1)}`;
/** A formula of `units` code units: odd, `1+...+1` of as many nodes; even, `11+1+...+1`. */
const textOfLength = (units: number) =>
  units % 2 === 1 ? ones((units + 1) / 2) : `11${'+1'.repeat((units - 2) / 2)}`;
const nodesOfLength = (units: number) => (units % 2 === 1 ? units : units - 1);
/** A formula of `nodes` nodes and as many code units: odd, `1+...+1`; even, `-1+1+...+1`. */
const textOfNodes = (nodes: number) =>
  nodes % 2 === 1 ? ones((nodes + 1) / 2) : `-${ones(nodes / 2)}`;
const valueOfNodes = (nodes: number) => (nodes % 2 === 1 ? (nodes + 1) / 2 : nodes / 2 - 2);

// Each fixed text is made once, at module load.
const BUILD_TEXT = ones((BUILD_TEXT_UNITS + 1) / 2);
const NODE_TEXT = ones(NODE_ONES);
const ENTRY_TEXT = 'IF(TRUE,1,A:A)';
const COMPARE_TEXT = '$A$1=$A$1';
const COMPARE_TAIL_TEXT = '$A$2=$A$2';
const TEXT_REF = '$A$1';
const TEXT_TAIL_REF = '$A$2';

const ONE: CalculatedValue = Object.freeze({ kind: 'number', value: 1 });
const TRUE: CalculatedValue = Object.freeze({ kind: 'boolean', value: true });
const textValue = (units: number): CalculatedValue =>
  Object.freeze({ kind: 'string', text: 'a'.repeat(units) });
const TEXT = textValue(TEXT_UNITS);
const NO_INPUTS: readonly CellArea[] = Object.freeze([]);

export const column = (left: number, top: number, rows: number, text: string): Block => ({
  top,
  left,
  rows,
  cols: 1,
  text,
});
const values = (top: number, left: number, rows: number, cols: number, value: CalculatedValue) =>
  rows > 0 && cols > 0 ? [{ top, left, rows, cols, value }] : [];
const cell = (row: number, col: number): CellArea => ({
  top: row,
  left: col,
  bottom: row,
  right: col,
});
const counts = (
  formulaCells: number,
  buildCodeUnits: number,
  graphReferences: number,
  runSteps: number,
  textCodeUnits: number
): Counts => ({
  'formula-cells': formulaCells,
  'build-code-units': buildCodeUnits,
  'graph-references': graphReferences,
  'run-steps': runSteps,
  'text-code-units': textCodeUnits,
});
const totals = (
  formulas: number,
  codeUnits: number,
  valueCells: number,
  numbers: number,
  dirty: number
): CalcTotals => ({
  formulas,
  codeUnits,
  valueCells,
  dirty,
  bytes: codeUnits + 8 * (numbers + dirty),
});

/** Decimal digits of a positive integer. */
const digits = (n: number) => String(n).length;
/** The sum of the digits of the row numbers 1 to `n`, in closed form over the powers of 10. */
export function digitSum(n: number): number {
  let sum = 0;
  for (let low = 1; low <= n; low *= 10) sum += n - low + 1;
  return sum;
}

/** The letters of the column names B, C, ..., of the first `v` value columns (at most 701). */
const letters = (v: number) => Math.min(v, 25) + 2 * Math.max(0, v - 25);

/** The input areas of `graph-references` at row `row`: the formula above, then `v` of B:AO. */
const graphInputs = (row: number, v: number): CellArea[] => [
  ...(row > 0 ? [cell(row - 1, 0)] : []),
  ...Array.from({ length: v }, (_, i) => cell(row, i + 1)),
];
const graphText = (row: number, v: number) =>
  graphInputs(row, v)
    .map((a) => cellName(a.top, a.left))
    .join('+');
/** The code units of `graphText(row, v)`, in closed form. */
const graphLength = (row: number, v: number) =>
  (row > 0 ? 1 + digits(row) : 0) + letters(v) + v * digits(row + 1) + v + (row > 0 ? 1 : 0) - 1;
/** The code units of the whole rows 0 to `f - 1`, each with all value references. */
const graphFullLength = (f: number) =>
  f === 0 ? 0 : 96 * f - 2 + GRAPH_VALUE_REFERENCES * digitSum(f) + digitSum(f - 1);
/** The value references of each row of a `graph-references` plan. */
function* graphRows(p: CalcPlan): Generator<number> {
  for (let r = 0; r < p.full; r += 1) yield GRAPH_VALUE_REFERENCES;
  yield* p.tail;
}

const BUILD_MUTATIONS: readonly CalcMutation[] = ['extra-formula', 'shifted-formulas'];
const RUN_MUTATIONS: readonly CalcMutation[] = [
  'extra-formula',
  'shifted-formulas',
  'substituted-text',
  'missing-dirty',
];

/** `step-text-units`: the tail formulas, from the tail `[L]` or `[L, 1]`. */
const compareTail = (p: CalcPlan) => ({ text: p.tail.length > 0 ? 1 : 0, one: p.tail[1] ?? 0 });

export const SPECS: Readonly<Record<CalcWorkloadKind, Spec>> = {
  // A1:A{n}, each `1`. One unit for each formula cell. The order: n visits, n queue entries, and
  // n ordered cells. Every count is whole: no tail.
  'formula-cells': {
    phase: 'build',
    field: 'maxFormulaCells',
    per: 1,
    base: 0,
    min: 1,
    plan: (n) => ({ full: n, tail: [] }),
    counts: ({ full: n }) => counts(n, n, 3 * n, 0, 0),
    totals: ({ full: n }) => totals(n, n, 0, 0, 0),
    extent: ({ full: n }) => ({ formulas: n, lastRow: n - 1, lastCol: 0 }),
    blocks: ({ full: n }) => [column(0, 0, n, '1')],
    *oracle({ full: n }) {
      for (let row = 0; row < n; row += 1) yield { row, col: 0, shape: { nodes: 1, inputs: [] } };
    },
    mutations: BUILD_MUTATIONS,
  },
  // A1:A{q}, each `1+1+...+1` of BUILD_TEXT_UNITS code units and as many nodes, then one formula
  // of the remaining r code units.
  'build-code-units': {
    phase: 'build',
    field: 'maxBuildCodeUnits',
    per: BUILD_TEXT_UNITS,
    base: 0,
    min: 1,
    plan: (units) => {
      const full = Math.floor(units / BUILD_TEXT_UNITS);
      const r = units - full * BUILD_TEXT_UNITS;
      return { full, tail: r > 0 ? [r] : [] };
    },
    counts: (p) => {
      const m = p.full + p.tail.length;
      return counts(m, p.units, 3 * m, 0, 0);
    },
    totals: (p) => totals(p.full + p.tail.length, p.units, 0, 0, 0),
    extent: (p) => {
      const m = p.full + p.tail.length;
      return { formulas: m, lastRow: m - 1, lastCol: 0 };
    },
    blocks: (p) => [
      ...(p.full > 0 ? [column(0, 0, p.full, BUILD_TEXT)] : []),
      ...p.tail.map((r) => column(0, p.full, 1, textOfLength(r))),
    ],
    *oracle(p) {
      const full = { nodes: BUILD_TEXT_UNITS, inputs: NO_INPUTS };
      for (let row = 0; row < p.full; row += 1) yield { row, col: 0, shape: full };
      for (const r of p.tail)
        yield { row: p.full, col: 0, shape: { nodes: nodesOfLength(r), inputs: NO_INPUTS } };
    },
    mutations: [...BUILD_MUTATIONS, 'substituted-text'],
  },
  // A{r} reads the formula above it and v value cells of B{r}:AO{r}, one reference each. With m
  // rows: (sum of v) + (m - 1) inputs; the order visits m formulas, m - 1 reader entries, 1
  // initial queue entry, m ordered cells, and m - 1 edges: (sum of v) + 5m - 2. A whole row has
  // v = 40 (45 units, 43 for the first); the last one or two rows hold the rest.
  'graph-references': {
    phase: 'build',
    field: 'maxGraphReferences',
    per: GRAPH_VALUE_REFERENCES + 5,
    base: -2,
    min: 4,
    plan: (units) => {
      const m = Math.ceil((units + 2) / (GRAPH_VALUE_REFERENCES + 5));
      const sum = units - 5 * m + 2;
      const full = Math.min(m, Math.floor(sum / GRAPH_VALUE_REFERENCES));
      const tail = Array.from({ length: m - full }, (_, i) =>
        i === 0 ? sum - full * GRAPH_VALUE_REFERENCES : 0
      );
      return { full, tail };
    },
    counts: (p) => {
      let units = graphFullLength(p.full);
      p.tail.forEach((v, i) => (units += graphLength(p.full + i, v)));
      return counts(p.full + p.tail.length, units, p.units, 0, 0);
    },
    totals: (p) => {
      const c = SPECS['graph-references'].counts(p);
      return totals(c['formula-cells'], c['build-code-units'], 0, 0, 0);
    },
    extent: (p) => {
      const m = p.full + p.tail.length;
      return {
        formulas: m,
        lastRow: m - 1,
        lastCol: p.full > 0 ? GRAPH_VALUE_REFERENCES : p.tail[0]!,
      };
    },
    blocks: (p) => {
      const texts: string[] = [];
      for (const v of graphRows(p)) texts.push(graphText(texts.length, v));
      return [{ top: 0, left: 0, rows: texts.length, cols: 1, texts }];
    },
    *oracle(p) {
      let row = 0;
      for (const v of graphRows(p)) {
        const inputs = graphInputs(row, v);
        yield { row, col: 0, shape: { nodes: 2 * inputs.length - 1, inputs } };
        row += 1;
      }
    },
    mutations: [...BUILD_MUTATIONS, 'substituted-text'],
  },
  // A1:A{q}, each `1+1+...+1` of 2 * 64 - 1 nodes, with no reference: per formula, 1 dirty
  // cell, 1 ordered cell, and 127 nodes. A tail formula of N nodes costs N + 2 steps; for a
  // remainder of 1 or 2, two formulas of 124 + r and 1 nodes take the place of the last whole one.
  'step-nodes': {
    phase: 'run',
    field: 'maxRunSteps',
    per: 2 * NODE_ONES + 1,
    base: 0,
    min: 3,
    plan: (units) => {
      const per = 2 * NODE_ONES + 1;
      const q = Math.floor(units / per);
      const r = units - q * per;
      if (r === 0) return { full: q, tail: [] };
      if (r >= 3) return { full: q, tail: [r - 2] };
      return { full: q - 1, tail: [per + r - 5, 1] };
    },
    counts: (p) => {
      const m = p.full + p.tail.length;
      const code = (2 * NODE_ONES - 1) * p.full + p.tail.reduce((a, n) => a + n, 0);
      return counts(m, code, 3 * m, p.units, 0);
    },
    totals: (p) => {
      const c = SPECS['step-nodes'].counts(p);
      return totals(c['formula-cells'], c['build-code-units'], 0, 0, c['formula-cells']);
    },
    extent: (p) => {
      const m = p.full + p.tail.length;
      return { formulas: m, lastRow: m - 1, lastCol: 0 };
    },
    blocks: (p) => [
      ...(p.full > 0 ? [column(0, 0, p.full, NODE_TEXT)] : []),
      ...p.tail.map((n, i) => column(0, p.full + i, 1, textOfNodes(n))),
    ],
    *oracle(p) {
      const full: CalculatedValue = { kind: 'number', value: NODE_ONES };
      for (let row = 0; row < p.full; row += 1) yield { row, col: 0, answer: full };
      for (const [i, n] of p.tail.entries())
        yield { row: p.full + i, col: 0, answer: { kind: 'number', value: valueOfNodes(n) } };
    },
    mutations: RUN_MUTATIONS,
  },
  // R1 is `SUM(A1:P{h})` over r whole rows of 16 ones and a last row of c ones (h = r, or r + 1
  // with c > 0): 16r + c positions; 1 dirty cell, 1 entry of the interval list, 1 ordered cell,
  // 2 nodes, and 1 area. The build: 1 input, 1 visit, 1 entry, 1 queue entry, 1 ordered cell.
  'step-range-cells': {
    phase: 'run',
    field: 'maxRunSteps',
    per: RANGE_COLUMNS,
    base: 6,
    min: 7,
    plan: (units) => {
      const full = Math.floor((units - 6) / RANGE_COLUMNS);
      const c = units - 6 - full * RANGE_COLUMNS;
      return { full, tail: c > 0 ? [c] : [] };
    },
    counts: (p) => counts(1, 9 + digits(p.full + p.tail.length), 5, p.units, 0),
    totals: (p) => {
      const cells = RANGE_COLUMNS * p.full + (p.tail[0] ?? 0);
      return totals(1, 9 + digits(p.full + p.tail.length), cells, cells, 1);
    },
    extent: (p) => ({
      formulas: 1,
      lastRow: p.full + p.tail.length - 1,
      lastCol: RANGE_COLUMNS + 1,
    }),
    blocks: (p) => [
      ...values(0, 0, p.full, RANGE_COLUMNS, ONE),
      ...values(p.full, 0, p.tail.length, p.tail[0] ?? 0, ONE),
      column(
        RANGE_COLUMNS + 1,
        0,
        1,
        `SUM(A1:${cellName(p.full + p.tail.length - 1, RANGE_COLUMNS - 1)})`
      ),
    ],
    *oracle(p) {
      const value = RANGE_COLUMNS * p.full + (p.tail[0] ?? 0);
      yield { row: 0, col: RANGE_COLUMNS + 1, answer: { kind: 'number', value } };
    },
    mutations: [...RUN_MUTATIONS, 'changed-value'],
  },
  // A1:A{k} hold ones and are dirty; C1:C64, each `IF(TRUE,1,A:A)`: 64 range entries of the whole
  // column A, read by no evaluation. Each dirty cell of A is 1 step and a lookup of all 127 nodes
  // of the index; then each formula is 1 index node, 1 ordered cell, and 3 nodes. The tail: b
  // dirty ones in B1:B{b}, each 1 step and a lookup of the root of the index only; and the dirty
  // formula C1, 1 step and no lookup. The build: 64 inputs, 63 inner nodes, and in the order 64
  // visits, 64 index nodes, 64 queue entries, and 64 ordered cells.
  'step-graph-entries': {
    phase: 'run',
    field: 'maxRunSteps',
    per: 2 * ENTRY_READERS,
    base: 5 * ENTRY_READERS,
    min: 2 * ENTRY_READERS + 5 * ENTRY_READERS,
    plan: (units) => {
      const full = Math.floor((units - 5 * ENTRY_READERS) / (2 * ENTRY_READERS));
      const rest = units - 5 * ENTRY_READERS - 2 * ENTRY_READERS * full;
      return { full, tail: rest > 0 ? [Math.floor(rest / 2), rest % 2] : [] };
    },
    counts: (p) => counts(ENTRY_READERS, 14 * ENTRY_READERS, 6 * ENTRY_READERS - 1, p.units, 0),
    totals: (p) => {
      const [b = 0, c1 = 0] = p.tail;
      return totals(ENTRY_READERS, 14 * ENTRY_READERS, p.full + b, p.full + b, p.full + b + c1);
    },
    extent: (p) => ({
      formulas: ENTRY_READERS,
      lastRow: Math.max(p.full, ENTRY_READERS) - 1,
      lastCol: 2,
    }),
    blocks: (p) => [
      ...values(0, 0, p.full, 1, ONE),
      ...values(0, 1, p.tail[0] ?? 0, 1, ONE),
      column(2, 0, ENTRY_READERS, ENTRY_TEXT),
    ],
    *dirty(p) {
      const [b = 0, c1 = 0] = p.tail;
      for (let row = 0; row < p.full; row += 1) yield { sheet: SHEET, row, col: 0 };
      for (let row = 0; row < b; row += 1) yield { sheet: SHEET, row, col: 1 };
      if (c1 === 1) yield { sheet: SHEET, row: 0, col: 2 };
    },
    *oracle() {
      for (let row = 0; row < ENTRY_READERS; row += 1) yield { row, col: 2, answer: ONE };
    },
    mutations: RUN_MUTATIONS,
  },
  // A1 holds 1000 code units of text; B1:B{q}, each `$A$1=$A$1`: per formula, 1 dirty cell, 1
  // ordered cell, 3 nodes, 2 cell reads, and 2 x 1000 code units compared. The result is TRUE, no
  // text result. The build: 2 inputs, 1 visit, 1 queue entry, and 1 ordered cell per formula.
  // The tail: A2 holds L code units and B{q+1} is `$A$2=$A$2`, 7 + 2L steps; an even remainder
  // adds `1` below it, 3 steps. A remainder that neither reaches takes the last whole formula.
  'step-text-units': {
    phase: 'run',
    field: 'maxRunSteps',
    per: 2 * TEXT_UNITS + 7,
    base: 0,
    min: 9,
    plan: (units) => {
      const per = 2 * TEXT_UNITS + 7;
      let full = Math.floor(units / per);
      let r = units - full * per;
      if (r === 0) return { full, tail: [] };
      if (r < 7 || r === 8) {
        full -= 1;
        r += per;
      }
      return r % 2 === 1 ? { full, tail: [(r - 7) / 2] } : { full, tail: [(r - 10) / 2, 1] };
    },
    counts: (p) => {
      const t = compareTail(p);
      const m = p.full + t.text + t.one;
      return counts(
        m,
        9 * (p.full + t.text) + t.one,
        5 * (p.full + t.text) + 3 * t.one,
        p.units,
        0
      );
    },
    totals: (p) => {
      const t = compareTail(p);
      const m = p.full + t.text + t.one;
      const code = 9 * (p.full + t.text) + t.one + TEXT_UNITS + (p.tail[0] ?? 0);
      return totals(m, code, 1 + t.text, 0, m);
    },
    extent: (p) => {
      const t = compareTail(p);
      return {
        formulas: p.full + t.text + t.one,
        lastRow: Math.max(p.full + t.text + t.one, 1 + t.text) - 1,
        lastCol: 1,
      };
    },
    blocks: (p) => {
      const t = compareTail(p);
      return [
        ...values(0, 0, 1, 1, TEXT),
        ...(t.text ? values(1, 0, 1, 1, textValue(p.tail[0]!)) : []),
        ...(p.full > 0 ? [column(1, 0, p.full, COMPARE_TEXT)] : []),
        ...(t.text ? [column(1, p.full, 1, COMPARE_TAIL_TEXT)] : []),
        ...(t.one ? [column(1, p.full + 1, 1, '1')] : []),
      ];
    },
    *oracle(p) {
      const t = compareTail(p);
      for (let row = 0; row < p.full + t.text; row += 1) yield { row, col: 1, answer: TRUE };
      if (t.one) yield { row: p.full + 1, col: 1, answer: ONE };
    },
    mutations: [...RUN_MUTATIONS, 'changed-value'],
  },
  // A1 holds 1000 code units of text; B1:B{q}, each `$A$1`: a text result of 1000 units each.
  // Per formula: 1 dirty cell, 1 ordered cell, 1 node, and 1 cell read; the build: 1 input,
  // 1 visit, 1 queue entry, and 1 ordered cell. The tail: A2 holds the remaining r code units,
  // and B{q+1} is `$A$2`.
  'text-code-units': {
    phase: 'run',
    field: 'maxTextCodeUnits',
    per: TEXT_UNITS,
    base: 0,
    min: 1,
    plan: (units) => {
      const full = Math.floor(units / TEXT_UNITS);
      const r = units - full * TEXT_UNITS;
      return { full, tail: r > 0 ? [r] : [] };
    },
    counts: (p) => {
      const m = p.full + p.tail.length;
      return counts(m, 4 * m, 4 * m, 4 * m, p.units);
    },
    totals: (p) => {
      const m = p.full + p.tail.length;
      return totals(m, 4 * m + TEXT_UNITS + (p.tail[0] ?? 0), 1 + p.tail.length, 0, m);
    },
    extent: (p) => {
      const m = p.full + p.tail.length;
      return { formulas: m, lastRow: Math.max(m, 1 + p.tail.length) - 1, lastCol: 1 };
    },
    blocks: (p) => [
      ...values(0, 0, 1, 1, TEXT),
      ...p.tail.map((r) => ({ top: 1, left: 0, rows: 1, cols: 1, value: textValue(r) })),
      ...(p.full > 0 ? [column(1, 0, p.full, TEXT_REF)] : []),
      ...p.tail.map(() => column(1, p.full, 1, TEXT_TAIL_REF)),
    ],
    *oracle(p) {
      for (let row = 0; row < p.full; row += 1) yield { row, col: 1, answer: TEXT };
      for (const r of p.tail) yield { row: p.full, col: 1, answer: textValue(r) };
    },
    mutations: [...RUN_MUTATIONS, 'changed-value'],
  },
};
