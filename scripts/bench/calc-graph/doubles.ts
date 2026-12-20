// Tiny test doubles of the formula benchmark workloads (workbook-formulas task 7.1). Test-only.
// Each double drives the real engine over a few synthetic cells, so the work check, the payload
// and the study exercise the real build and run paths. A double has no answer oracle; only the
// real workloads (`workload-table.ts`) bind exact answers. Every double is marked `double: true`,
// and a controlled study refuses it. The real workloads come from `workloads.ts`, with the same
// contract (`workload-types.ts`).
//
// The unit counts are fixed: the cell count for the build double, and recorded engine counts for
// the run doubles. A change of the engine's step accounting fails the work check here first.
import { sheetNameKey } from '@xlsx-editor.dev/core/store';
import type { CalculatedValue } from '../../../packages/server/src/formula/formula-values';
import { buildFormulaGraph } from '../../../packages/server/src/formula-engine/graph';
import { runFormulas } from '../../../packages/server/src/formula-engine/run';
import type {
  CellArea,
  CellSource,
  FormulaCell,
  SourceCell,
} from '../../../packages/server/src/formula-engine/source';
import type {
  EngineLimits,
  Limit,
} from '../../../packages/server/src/formula-engine/engine-limits';
import { summarizeGraph, summarizeRun } from './summary';
import type { Measured, PreparedWorkload, Workload, WorkloadSize } from './workload-types';

const SHEET = 'S1';
const ROWS = 8;

/**
 * One sheet: column A holds values, column B holds one formula per row. The cells are a fixed
 * table of this file; `cells` yields the existing cells only, in sheet order.
 */
function columnSource(
  value: (row: number) => CalculatedValue,
  formula: (row: number) => string
): CellSource {
  const key = sheetNameKey(SHEET);
  const cell = (row: number, col: number): SourceCell => {
    if (row < 0 || row >= ROWS) return { kind: 'empty' };
    if (col === 0) return value(row);
    if (col === 1) return { kind: 'formula', text: formula(row), type: 'normal', stored: null };
    return { kind: 'empty' };
  };
  return {
    sheet: (k) => (k === key ? { id: SHEET } : undefined),
    cell: (sheet, row, col) => (sheet === SHEET ? cell(row, col) : { kind: 'empty' }),
    *cells(sheet: string, area: CellArea) {
      if (sheet !== SHEET) return;
      for (let row = Math.max(0, area.top); row <= Math.min(ROWS - 1, area.bottom); row++)
        for (let col = Math.max(0, area.left); col <= Math.min(1, area.right); col++)
          yield { row, col, input: cell(row, col) };
    },
    name: () => undefined,
    *formulas(): Iterable<FormulaCell> {
      for (let row = 0; row < ROWS; row++) yield { sheet: SHEET, row, col: 1, available: true };
    },
  };
}

const numbers = () =>
  columnSource(
    (row) => ({ kind: 'number', value: row + 1 }),
    (row) => `A${row + 1}*2+SUM(A1:A${row + 1})`
  );
const texts = () =>
  columnSource(
    () => ({ kind: 'string', text: 'ab' }),
    (row) => `A${row + 1}&A${row + 1}`
  );

/** Recorded unit counts of the run doubles. */
export const DOUBLE_UNITS = Object.freeze({
  'double-build-cells': ROWS,
  'double-run-steps': 124,
  'double-run-text': 32,
});

/** A double refuses the size `caps`: it cannot reach a real cap. */
function tinyOnly(size: WorkloadSize): void {
  if (size !== 'tiny') throw new Error('double-size');
}

/** The `EngineLimits` field of each cap of a double. */
const FIELDS = {
  'formula-cells': 'maxFormulaCells',
  'run-steps': 'maxRunSteps',
  'text-code-units': 'maxTextCodeUnits',
} as const;

function double(
  id: keyof typeof DOUBLE_UNITS,
  unit: 'build' | 'run',
  cap: keyof typeof FIELDS,
  make: () => CellSource
): Workload {
  const units = DOUBLE_UNITS[id];
  const pass = (source: CellSource, limits?: Partial<EngineLimits>): Measured | Limit => {
    if (unit === 'build') {
      const r = buildFormulaGraph(source, limits);
      return r.status === 'done'
        ? {
            status: 'done',
            units: r.work[cap],
            summarize: () => summarizeGraph(r.graph),
            exact: () => false,
          }
        : r;
    }
    const r = runFormulas(source, source.formulas(), limits ? { limits } : {});
    return r.status === 'done'
      ? {
          status: 'done',
          units: r.work[cap],
          summarize: () => summarizeRun(r),
          exact: () => summarizeRun(r).results === ROWS,
        }
      : r;
  };
  return Object.freeze({
    id,
    unit,
    cap,
    double: true,
    granularity: 1,
    sizeOf: (size: WorkloadSize) => (size === 'tiny' ? 1 : 0),
    unitsAt: (n: number) => (n === 1 ? units : -1),
    resultsAt: (n: number) => (n === 1 ? ROWS : -1),
    prepare(size: WorkloadSize): PreparedWorkload {
      tinyOnly(size);
      const source = make();
      return {
        size: 1,
        units,
        granularity: 1,
        results: ROWS,
        timed: () => pass(source),
        bounded(limit) {
          const r = pass(source, { [FIELDS[cap]]: limit });
          return r.status === 'done' ? { status: 'done' } : r;
        },
        // A double has no oracle of its answers: its reference is its own engine pass, made
        // without `timed`, with the result count of the table.
        oracle() {
          const r = pass(source);
          if (r.status !== 'done') return null;
          const s = r.summarize();
          return s.results === ROWS ? s : null;
        },
      };
    },
  });
}

export const DOUBLE_WORKLOADS: readonly Workload[] = Object.freeze([
  double('double-build-cells', 'build', 'formula-cells', numbers),
  double('double-run-steps', 'run', 'run-steps', numbers),
  double('double-run-text', 'run', 'text-code-units', texts),
]);
