/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The run of the formula engine (designs D1 and D6 of the change `workbook-formulas`, task 5.2):
// `runFormulas`, the inputs of a run, the `circular` and `blocked` cells of `reachFormulas`, the
// run caps, and the `limit` result.
//
// - A run builds its own graph (`buildFormulaGraph`), takes the reached cells of the dirty
//   cells (`reachFormulas`), and evaluates the cells of `order` in that order, with the step
//   count of the run starting at the steps of the reach. The engine never reads
//   `/xl/calcChain.xml` for the order, although ECMA-376 Part 1, 18.17.6.4 names the
//   calculation chain: the chain comes from the file and can be wrong.
// - Inputs (design D6). A formula reads a reached cell by the result of this run, and every
//   other cell by its stored value: a formula cell, supported or not, by its stored `x:v`
//   (18.3.1.96, an `ST_Xstring`, 22.9.2.19), or `unknown-input` when it has none. A formula whose evaluation reads a reached
//   cell that is unsupported is `input-not-calculated`, with the first such cell that the
//   evaluation reads as the subject. The read records it when it happens, so an earlier
//   unsupported operand, such as the external reference of `[1]S!A1+(-B2)`, cannot hide it.
// - Each cell of `circular` is `circular-reference`. Each cell of `blocked` is
//   `input-not-calculated`, with the first input cell in the formula text that is in `circular`
//   or `blocked` as the subject: a simple name counts as its target at the place of the name,
//   and the cells of a range count row by row. A formula cell of a sheet that the source cannot
//   give is `outside-subset` with `unreached-sheet`. An array formula, an `x:f` (`CT_CellFormula`,
//   18.3.1.40) whose `@t` (`ST_CellFormulaType`, 18.18.6) is `array`, is `array-formula`, and a
//   data table (`@t` `dataTable`) is `data-table`. A range
//   operator (18.17.2.2) with a function result as an operand, such as `A1:INDEX(C:C,1)`, is
//   `dynamic-range` if an evaluation reaches it. Its span can include cells with no direct edge.
// - A cap of the build, the reach, or the run gives `{ status: 'limit', cap }` and no results.
//
// Functions come with the evaluator (task 6.1 and later): the run does not name any function.
import { formatCellRef } from '@xlsx-editor.dev/core/store';
import {
  unsupported,
  type FormulaResult,
  type OperandValue,
  type Unsupported,
} from '../formula/formula-values';
import {
  CapReached,
  RunCounter,
  resolveEngineLimits,
  type EngineLimits,
  type EngineWork,
  type Limit,
} from './engine-limits';
import { evaluateTree, type EvalContext } from './evaluate';
import {
  buildFormulaGraph,
  formulaAt,
  reachFormulas,
  type FormulaGraph,
  type GraphFormula,
  type FormulaInput,
} from './graph';
import type { SharedRanges } from './criteria/shared-ranges';
import { nameResolver } from './names';
import { rangeReader, type FormulaSourceCell } from './range-reads';
import type { FunctionEntry } from './functions';
import type { CellRef, CellSource, SheetId } from './source';

/** The options of a run. `now` is the local time as a serial date-time (18.17.4.1). */
export interface RunOptions {
  readonly now?: number;
  readonly limits?: Partial<EngineLimits>;
}

/**
 * The results of a run: the reached cells only, by sheet and by the text of `formatCellRef`,
 * such as `B1`. A cap gives `Limit` and no results.
 */
export type RunResult =
  | {
      readonly status: 'done';
      readonly work: EngineWork;
      readonly results: Map<SheetId, Map<string, FormulaResult>>;
    }
  | Limit;

/**
 * Calculate the formulas that a change of the `dirty` cells reaches (design D6). A full run is
 * `runFormulas(source, source.formulas(), options)`.
 */
export function runFormulas(
  source: CellSource,
  dirty: Iterable<CellRef>,
  options: RunOptions = {}
): RunResult {
  const built = buildFormulaGraph(source, options.limits);
  if (built.status !== 'done') return built;
  const reach = reachFormulas(built.graph, dirty, options.limits);
  if (reach.status !== 'done') return reach;
  try {
    const counter = new RunCounter(resolveEngineLimits(options.limits), reach.steps);
    const results = run(source, built.graph, reach, counter, options.now);
    return {
      status: 'done',
      results,
      work: { ...built.work, 'run-steps': counter.steps, 'text-code-units': counter.textUnits },
    };
  } catch (error) {
    if (error instanceof CapReached) return { status: 'limit', cap: error.cap };
    throw error;
  }
}

/** The reached cells of a reach, as `reachFormulas` gives them. */
interface Reached {
  readonly order: readonly CellRef[];
  readonly circular: readonly CellRef[];
  readonly blocked: readonly CellRef[];
}

function run(
  source: CellSource,
  graph: FormulaGraph,
  reach: Reached,
  counter: RunCounter,
  now: number | undefined
) {
  const idOf = (ref: CellRef) => formulaAt(graph, ref)!;
  /** The result of each reached cell, by formula index, once the run has it. */
  const results = new Map<number, FormulaResult>();
  const reached = new Set<number>();
  for (const list of [reach.order, reach.circular, reach.blocked])
    for (const ref of list) reached.add(idOf(ref));

  // The cells of `circular` and `blocked`, by sheet, in sheet order (row, then column).
  const stopped = new Map<SheetId, CellRef[]>();
  const stoppedIds = new Set<number>();
  for (const ref of [...reach.circular, ...reach.blocked]) {
    stoppedIds.add(idOf(ref));
    let list = stopped.get(ref.sheet);
    if (!list) stopped.set(ref.sheet, (list = []));
    list.push(ref);
  }
  for (const list of stopped.values()) list.sort((a, b) => a.row - b.row || a.col - b.col);

  for (const ref of reach.circular) results.set(idOf(ref), unsupported('circular-reference'));
  for (const ref of reach.blocked) {
    const id = idOf(ref);
    results.set(id, blockedResult(source, graph, id, stopped, stoppedIds, counter));
  }

  for (const ref of reach.order) {
    const id = idOf(ref);
    results.set(
      id,
      evaluateCell(source, graph.formulas[id]!, counter, now, (input, cell, subject) => {
        const other = formulaAt(graph, input);
        if (other !== undefined && reached.has(other)) {
          const result = results.get(other);
          // The order puts each input before its readers, so a reached input has its result.
          if (result === undefined || result.kind === 'unsupported') return undefined;
          return result;
        }
        return cell.stored ?? unsupported('unknown-input', subject);
      })
    );
  }

  // The results in the order of `formulas()`, so a run gives the same map each time.
  const out = new Map<SheetId, Map<string, FormulaResult>>();
  for (const id of [...results.keys()].sort((a, b) => a - b)) {
    const result = results.get(id)!;
    const { sheet, row, col } = graph.formulas[id]!.ref;
    let sheetResults = out.get(sheet);
    if (!sheetResults) out.set(sheet, (sheetResults = new Map()));
    sheetResults.set(formatCellRef({ row, col }), result);
  }
  return out;
}

/**
 * The value of a formula cell input: a value, or undefined for a reached cell that is
 * unsupported, which makes the reader `input-not-calculated`.
 */
type InputRead = (
  ref: CellRef,
  cell: FormulaSourceCell,
  subject: string
) => OperandValue | Unsupported | undefined;

/** The result of one cell of `order`. */
// Connected runs provide each prerequisite and record the precise reads.
// Only the isolated runner above may fall back to a stored input.
export function evaluateCell(
  source: CellSource,
  formula: GraphFormula,
  counter: RunCounter,
  now: number | undefined,
  read: InputRead,
  connected?: {
    readonly functions: ReadonlyMap<string, FunctionEntry>;
    readonly mode?: import('./functions/table').FunctionContext['mode'];
    readonly lexical?: true | undefined;
    readonly localWork?: EvalContext['localWork'];
    readonly samples?: ((site: number, offset: number) => number) | undefined;
    readonly rowFacts?: import('./functions/table').FunctionContext['rowFacts'];
    readonly observe?: ((input: FormulaInput) => void) | undefined;
    readonly pending?: (input: CellRef) => boolean;
    /** One store for each pass, never for two: a later pass can change a formula input. */
    readonly shared?: SharedRanges | undefined;
  }
): FormulaResult {
  if (!formula.available) return unsupported('outside-subset', 'unreached-sheet');
  if (formula.type === 'array') return unsupported('outside-subset', 'array-formula');
  if (formula.type === 'dataTable') return unsupported('outside-subset', 'data-table');
  if (!formula.tree) return unsupported('unreadable-formula');
  const { sheet, row, col } = formula.ref;
  let first: string | undefined;
  const names = nameResolver({ source, sheet, counter });
  const reader = rangeReader({
    source,
    sheet,
    row,
    col,
    counter,
    name: names.resolve,
    structured: formula.structured,
    ...(connected?.observe ? { observe: connected.observe } : {}),
    ...(connected?.pending ? { pending: connected.pending } : {}),
    peek: (ref, cell) => read(ref, cell, ''),
    input: (ref, cell, subject) => {
      const value = read(ref, cell, subject);
      if (value !== undefined) return value;
      // The first reached input that is unsupported, when the read happens (design D6).
      first ??= subject;
      return unsupported('input-not-calculated', subject);
    },
  });
  const result = evaluateTree(formula.tree, {
    sheet,
    row,
    col,
    counter,
    references: reader,
    mode: connected?.mode,
    rowFacts: connected?.rowFacts,
    samples: connected?.samples,
    local: connected?.lexical ? { depth: 0 } : undefined,
    localWork: connected?.localWork,
    ...(connected ? { functions: connected.functions } : { dynamicRanges: formula.dynamicRanges }),
    ...(now === undefined ? {} : { now }),
    ...(connected?.shared ? { shared: connected.shared } : {}),
  });
  if ('status' in result) throw new CapReached(result.cap);
  return first === undefined ? result : unsupported('input-not-calculated', first);
}

/**
 * The result of a `blocked` cell: `input-not-calculated`, with the first input cell in the
 * formula text that is in `circular` or `blocked` as its subject (design D6). Each area of an
 * input is one step before its check, and each further stopped cell that a range checks is one
 * step.
 */
function blockedResult(
  source: CellSource,
  graph: FormulaGraph,
  id: number,
  stopped: ReadonlyMap<SheetId, readonly CellRef[]>,
  stoppedIds: ReadonlySet<number>,
  counter: RunCounter
): FormulaResult {
  const formula = graph.formulas[id]!;
  const { sheet, row, col } = formula.ref;
  const reader = rangeReader({
    source,
    sheet,
    row,
    col,
    counter,
    name: () => unsupported('unreadable-formula'),
  });
  for (const input of formula.inputs) {
    const cells = stopped.get(input.sheet) ?? [];
    for (const area of input.areas) {
      // Each area of an input is one step before the check, on any sheet: a single cell is one
      // position lookup, and a range checks the stopped cells of its sheet, one step for each
      // cell after the first.
      counter.step();
      if (area.top === area.bottom && area.left === area.right) {
        const other = formulaAt(graph, { sheet: input.sheet, row: area.top, col: area.left });
        if (other !== undefined && stoppedIds.has(other))
          return unsupported(
            'input-not-calculated',
            reader.subject(input.sheet, area.top, area.left, area.prefix)
          );
        continue;
      }
      for (let i = 0; i < cells.length; i += 1) {
        if (i > 0) counter.step();
        const cell = cells[i]!;
        if (
          cell.row >= area.top &&
          cell.row <= area.bottom &&
          cell.col >= area.left &&
          cell.col <= area.right
        )
          return unsupported(
            'input-not-calculated',
            reader.subject(input.sheet, cell.row, cell.col, area.prefix)
          );
      }
    }
  }
  // A blocked cell has an input in `circular` or `blocked`; no subject is left only if not.
  return unsupported('input-not-calculated');
}
