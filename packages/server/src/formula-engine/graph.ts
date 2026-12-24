/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The dependency graph of the formula engine (design D6 of the change `workbook-formulas`, task
// 5.1): `buildFormulaGraph`, the interval lists, the build caps, and `reachFormulas` with its
// order, its cycles, and its steps.
//
// - Build. `buildFormulaGraph` reads each formula of `formulas()` once: the text of its `x:f`
//   (`CT_CellFormula`, ECMA-376 Part 1, 18.3.1.40), which it parses (18.17.2). Each cell
//   reference (18.17.2.3) that the formula can read is an entry: a single cell in a `Map` by
//   cell key, any other area in an interval list of its sheet, sorted by its first row, so a
//   whole column is one entry. The reference operators of 18.17.2.2 give their exact areas: the
//   area between the operands for the range, the common areas for the intersection, and both
//   sides for the union. A simple name gives its target: the text of its `x:definedName`
//   (`CT_DefinedName`, 18.2.5), with the scope rules of `names.ts` (design D4). The references
//   inside a function argument are entries too, whether or not an evaluation reads them, so a
//   function task adds evaluation only. A range with a function result as an operand, such as
//   `A1:INDEX(C:C,1)`, can span cells that no entry holds: the build marks it. The evaluator refuses
//   that range only if it opens the node (18.17.7.147 and 18.17.7.148). A reference that names no cells of this workbook (an external workbook, a sheet range,
//   an undefined or unavailable sheet, an undefined name, or a name whose text holds constants
//   only) is no entry: its result does not depend on a cell. A structured reference gives the
//   area of its table (`CT_Table`, 18.5.1.2), by the rules of `structured.ts`. A name or a
//   structured reference whose cells the build cannot know is no entry, but it makes its formula
//   a reader of every cell (see "Spans").
// - Spans. A cell that a dynamic reference can name, and that no entry holds, can change the
//   result of its formula, so a change to it reaches the formula. The build never evaluates the
//   call. It takes the cells that the result can name from the arguments: `INDEX` (18.17.7.166)
//   names a cell of its `reference`, `IF` (18.17.7.147) one of its two values, `IFERROR`
//   (18.17.7.148) its `value` or its `value-if-error`, and `CHOOSE` (18.17.7.39) an argument
//   of its `argument-list`. `OFFSET` (18.17.7.245) can name any cell of the sheet of its
//   `reference`. `INDIRECT` (18.17.7.167) and any other function can name any cell. A range of
//   two areas on one sheet spans their bounding box (18.17.2.2). Each such range, at the top of
//   its chain of reference operators, and each `OFFSET` or `INDIRECT` outside such a chain,
//   gives one span for each sheet that it can name: its bounding box there, in a second interval
//   list of the sheet. A reference that can name any cell of any sheet, such as `INDIRECT`,
//   gives a reader of every cell instead. So does a name that the run refuses and that can read
//   a cell: a name with a prefix that names no sheet, a sheet-qualified name with no definition
//   in that scope, two names of one key, a table name, and a defined name that is neither simple
//   nor constant. So does a structured reference that does not bind. A span is no edge: a change to a cell of a span
//   reaches its formula, which the run refuses, but the order and the cycles use the edges of
//   the entries only, so a span that holds its own formula makes no cycle.
// - Order. The build gives the order of a full run: Kahn's algorithm over every formula, with an
//   explicit queue that takes the smallest `formulas()` index first. An isolated run orders its
//   reached cells as a full run does, and reads no formula outside the reach; a reached cell
//   that refers to a cycle outside the run, which a full run does not order, comes after them. The engine never reads `/xl/calcChain.xml`,
//   although 18.17.6.4 names the calculation chain as the order: the chain comes from the file
//   and can be wrong.
// - Cycles. A reached cell left after the order is in a cycle, or refers to one. A strongly
//   connected set of two or more cells, or a cell that refers to itself (directly, through a
//   range, or through a simple name), is `circular`. Each other cell left is `blocked`.
//
// Work (design D6, AGENTS.md "Resource limits"): each formula cell counts against the formula
// cap, each code unit tokenized against the build cap (formula text, names, sheet names, and the
// text of a name), and each entry, each area that a union or a range reads, and each pair of
// areas that an intersection checks against the reference cap, before the build reads or
// allocates it. The spans count against the reference cap too: each area or sheet box that a
// span reads or joins, and each span or reader of every cell that the build stores. Each
// interval list has a skip index (`graph-areas.ts`), and each inner node of an index counts
// against the reference cap before the build allocates it. The order of a full run counts
// against the reference cap: each formula that it reads, each single-cell entry and each node
// of an index that it checks, each cell that it initially queues or orders, and each edge.
// `reachFormulas` counts one step for each dirty cell, each single-cell entry and each node of
// an index that it checks, each reader of every cell once, each cell that it orders, and each
// edge that the order or the cycle split visits, before the work. A cap gives `Limit` and no
// result. Each walk uses explicit stacks or queues.
import {
  formatCellRef,
  sheetNameKey,
  tokenizeFormula,
  type SheetPrefix,
} from '@xlsx-editor.dev/core/store';
import {
  parseFormulaText,
  operandsOf,
  type FormulaNode,
  type FormulaTree,
} from '../formula/parser';
import {
  CapReached,
  RunCounter,
  resolveEngineLimits,
  type EngineCap,
  type EngineLimits,
  type EngineWork,
  type Limit,
} from './engine-limits';
import {
  ANY_CELL,
  NO_CELLS,
  REFERENCE_OPERATORS,
  boundingBox,
  buildAreaIndex,
  compareAreas,
  hullOperations,
  innerNodes,
  passedOperands,
  spanCall,
  visitAreas,
  type AreaIndex,
  type Box,
  type Hull,
  type SheetSpan,
} from './graph-areas';
import { simpleNameTarget } from './names';
import { areaOf } from './range-reads';
import type { CellArea, CellRef, CellSource, FormulaType, SheetId } from './source';
import { structuredBinder, type StructuredArea } from './structured';

/** An area of an input, with its sheet prefix as the formula writes it, for subjects (D1). */
export type InputArea = CellArea & { readonly prefix?: string };

/**
 * One input of a formula: the areas of one sheet that a reference, a reference operator, or a
 * simple name names, at the offset of its first token in the formula text (design D6,
 * "Inputs").
 */
export interface FormulaInput {
  /** Recheck on edits, without waiting for a result from this cell. */
  readonly metadata?: true;
  readonly sheet: SheetId;
  readonly areas: readonly InputArea[];
  readonly start: number;
}

/** One formula cell of the graph, at its `formulas()` index. */
export interface GraphFormula {
  readonly ref: CellRef;
  /** False for a sheet that the source cannot give (`unreached-sheet`, design D1). */
  readonly available: boolean;
  readonly type: FormulaType | null;
  /** The parsed tree, or null when the text does not parse or the sheet is not available. */
  readonly tree: FormulaTree | null;
  /** The inputs in the order of the formula text. */
  readonly inputs: readonly FormulaInput[];
  /**
   * Marks reference operators over a dynamic range such as `A1:INDEX(C:C,1)`. The evaluator
   * checks the mark on each range it visits. A skipped branch still has its graph entries.
   */
  readonly dynamicRanges: Uint8Array | undefined;
  /** The area of each structured reference that binds. The evaluator refuses any other one. */
  readonly structured?: StructuredAreas | undefined;
}

/** By node of one tree. Formulas can share a node, so the areas belong to one formula. */
export type StructuredAreas = ReadonlyMap<FormulaNode, StructuredArea>;

/** An entry of an interval list: an area and the formula that reads it. */
interface RangeEntry {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
  readonly reader: number;
}

/** The entries of one sheet. */
interface SheetEntries {
  /** Readers of single cells, by `cellKey`. */
  readonly cells: Map<number, number[]>;
  /** Areas of more than one cell, sorted by their first row, then their first column. */
  readonly ranges: RangeEntry[];
  /** The skip index of `ranges`. */
  readonly rangeIndex: AreaIndex;
  /** The spans of dynamic references: no edge, in the order of `ranges`. */
  readonly spans: RangeEntry[];
  /** The skip index of `spans`. */
  readonly spanIndex: AreaIndex;
}

/** The graph of design D6. Build it with `buildFormulaGraph`. */
export interface FormulaGraph {
  /** Each formula cell, in the order of `formulas()`. */
  readonly formulas: readonly GraphFormula[];
  /** The formula index at each formula cell, by sheet and `cellKey`. */
  readonly positions: ReadonlyMap<SheetId, ReadonlyMap<number, number>>;
  readonly entries: ReadonlyMap<SheetId, SheetEntries>;
  /** The count of entries (graph references). */
  readonly references: number;
  /**
   * The formulas with a dynamic reference, a name, or a structured reference that can name any
   * cell of any sheet: no edge.
   */
  readonly anywhere: readonly number[];
  /**
   * The place of each formula in the order of a full run, by formula index, or -1 for a formula
   * in a cycle or one that refers to a cycle.
   */
  readonly rank: Int32Array;
}

/** The numeric key of a cell: the row, then the column, in one safe integer. */
const COLUMNS = 16384;
export const cellKey = (row: number, col: number): number => row * COLUMNS + col;

/** The formula index at a cell, or undefined. */
export function formulaAt(graph: FormulaGraph, ref: CellRef): number | undefined {
  return graph.positions.get(ref.sheet)?.get(cellKey(ref.row, ref.col));
}

/** The counts of a build against its caps. Each charge comes before its work. */
class BuildCounter {
  private readonly used = new Map<EngineCap, number>();
  constructor(private readonly limits: EngineLimits) {}

  snapshot(): EngineWork {
    return {
      'formula-cells': this.used.get('formula-cells') ?? 0,
      'build-code-units': this.used.get('build-code-units') ?? 0,
      'graph-references': this.used.get('graph-references') ?? 0,
      'run-steps': 0,
      'text-code-units': 0,
    };
  }

  charge(cap: 'formula-cells' | 'build-code-units' | 'graph-references', units: number): void {
    const max =
      cap === 'formula-cells'
        ? this.limits.maxFormulaCells
        : cap === 'build-code-units'
          ? this.limits.maxBuildCodeUnits
          : this.limits.maxGraphReferences;
    const used = this.used.get(cap) ?? 0;
    if (!Number.isSafeInteger(units) || units < 0 || units > max - used) throw new CapReached(cap);
    this.used.set(cap, used + units);
  }
}

/**
 * The reference value of a node at build time. `ref` names areas of one sheet. `value` is no
 * reference: a reference operator on it stops, and the result reads no cell of the operator.
 * `dynamic` is a function call, which can give a reference in a later task.
 */
type Static =
  | { readonly kind: 'ref'; readonly sheet: SheetId; readonly areas: readonly InputArea[] }
  | { readonly kind: 'value' }
  | { readonly kind: 'dynamic' };

const VALUE: Static = { kind: 'value' };
const DYNAMIC: Static = { kind: 'dynamic' };

/** The tokens of a constant: literals and operators, with no reference, name, or call. */
const CONSTANT_TOKENS: ReadonlySet<string> = new Set([
  'number',
  'string',
  'boolean',
  'error',
  'operator',
  'open',
  'close',
  'arrayOpen',
  'arrayClose',
  'separator',
  'space',
]);

/** Bind references for a single source. The connected index and the
 * isolated run use the same name, range and reference operator rules. */
export function referenceBinder(
  source: Pick<CellSource, 'name' | 'sheet' | 'table'>,
  counter: Pick<BuildCounter, 'charge'>
) {
  /**
   * The sheet of a prefix: its id, `undefined` for a prefix that names no sheet of the workbook,
   * or null for an external workbook, a sheet range, or an unavailable sheet.
   */
  const prefixSheet = (
    prefix: SheetPrefix | undefined,
    formulaSheet: SheetId
  ): SheetId | undefined | null => {
    if (!prefix) return formulaSheet;
    if (prefix.book !== undefined || prefix.sheets.length !== 1) return null;
    const name = prefix.sheets[0]!;
    counter.charge('build-code-units', name.length);
    const found = source.sheet(sheetNameKey(name));
    if (found === undefined) return undefined;
    return 'id' in found ? found.id : null;
  };
  const sheetOf = (prefix: SheetPrefix | undefined, formulaSheet: SheetId): SheetId | null => {
    return prefixSheet(prefix, formulaSheet) ?? null;
  };

  /**
   * Whether the formula of the current `inputsOf` has a name or a structured reference whose
   * cells the build cannot know, so that any change can change its result (design D6, "Spans").
   */
  let opaque = false;
  const bindStructured = structuredBinder(source, (units) =>
    counter.charge('build-code-units', units)
  );

  /**
   * Whether the text of a defined name (an `ST_Formula`, 18.18.35) holds only constants and
   * operators (18.17.2), so that it can read no cell. Each code unit counts before the tokenizer
   * reads it again.
   */
  const constantText = (text: string): boolean => {
    counter.charge('build-code-units', text.length);
    const read = tokenizeFormula(text);
    return read.ok && read.tokens.every((token) => CONSTANT_TOKENS.has(token.kind));
  };

  /**
   * The target of a name, by the rules of `names.ts` (design D4). A name that the run refuses
   * and that can read a cell makes the formula `opaque`: a name with a prefix that names no
   * sheet, which can name a workbook (18.17.2.5), a sheet-qualified name with no definition in
   * that scope, two names of one key, a table name (`CT_Table`, 18.5.1.2), and a defined name
   * (`CT_DefinedName`, 18.2.5) that is not simple and not constant. An undefined name with no
   * prefix is `#NAME?` (18.17.3), and a prefix of an external workbook, a sheet range, or an
   * unavailable sheet names no cell of this workbook, as a direct reference does.
   */
  const nameTarget = (node: Extract<FormulaNode, { kind: 'name' }>, sheet: SheetId): Static => {
    counter.charge('build-code-units', node.name.length);
    const key = sheetNameKey(node.name);
    let input;
    if (node.sheet) {
      const scope = prefixSheet(node.sheet, sheet);
      if (scope === null) return VALUE;
      input = scope === undefined ? undefined : source.name(key, scope);
      if (input === undefined) {
        opaque = true;
        return VALUE;
      }
    } else {
      input = source.name(key, sheet) ?? source.name(key, null);
      if (input === undefined) return VALUE;
    }
    if (input.kind !== 'defined') {
      opaque = true;
      return VALUE;
    }
    counter.charge('build-code-units', input.text.length);
    const target = simpleNameTarget(input.text);
    if (!target) {
      if (!constantText(input.text)) opaque = true;
      return VALUE;
    }
    const at = sheetOf(target.sheet, sheet);
    if (at === null) return VALUE;
    return { kind: 'ref', sheet: at, areas: [{ ...areaOf(target), prefix: target.sheet!.raw }] };
  };

  /** The value of a reference operator on two static values (18.17.2.2), as `range-reads.ts`. */
  const operator = (kind: string, a: Static, b: Static): Static => {
    if (a.kind === 'dynamic' || b.kind === 'dynamic') return DYNAMIC;
    if (a.kind !== 'ref' || b.kind !== 'ref' || a.sheet !== b.sheet) return VALUE;
    // Each area that a union or a range reads, and each pair that an intersection checks,
    // counts against the reference cap before the work, as the steps of `range-reads.ts` do.
    counter.charge(
      'graph-references',
      kind === 'intersect' ? a.areas.length * b.areas.length : a.areas.length + b.areas.length
    );
    if (kind === 'union') return { kind: 'ref', sheet: a.sheet, areas: [...a.areas, ...b.areas] };
    if (kind === 'range') {
      let { top, left, bottom, right } = a.areas[0]!;
      for (const areas of [a.areas, b.areas])
        for (const area of areas) {
          top = Math.min(top, area.top);
          left = Math.min(left, area.left);
          bottom = Math.max(bottom, area.bottom);
          right = Math.max(right, area.right);
        }
      const prefix = a.areas[0]!.prefix;
      const area =
        prefix === undefined ? { top, left, bottom, right } : { top, left, bottom, right, prefix };
      return { kind: 'ref', sheet: a.sheet, areas: [area] };
    }
    const common: InputArea[] = [];
    for (const x of a.areas)
      for (const y of b.areas) {
        const top = Math.max(x.top, y.top);
        const left = Math.max(x.left, y.left);
        const bottom = Math.min(x.bottom, y.bottom);
        const right = Math.min(x.right, y.right);
        const prefix = x.prefix ?? y.prefix;
        if (top <= bottom && left <= right)
          common.push(
            prefix === undefined
              ? { top, left, bottom, right }
              : { top, left, bottom, right, prefix }
          );
      }
    return common.length === 0 ? VALUE : { kind: 'ref', sheet: a.sheet, areas: common };
  };

  /** The hull of a static value: the bounding box of its areas. Each area counts first. */
  const valueHull = (value: Static): Hull => {
    if (value.kind === 'dynamic') return ANY_CELL;
    if (value.kind !== 'ref') return NO_CELLS;
    counter.charge('graph-references', value.areas.length);
    let box: Box = value.areas[0]!;
    for (const area of value.areas) box = boundingBox(box, area);
    return { any: false, boxes: new Map([[value.sheet, box]]) };
  };

  const { operatorHull, callHull } = hullOperations((units) =>
    counter.charge('graph-references', units)
  );

  /**
   * The spans of a formula with a dynamic range or a span call (design D6, "Spans" above).
   * `spanning` marks each reference operator over a range with a dynamic operand. A pass from
   * the root down marks the nodes whose hull a span needs; a pass up gives their hulls. Each
   * operand index is smaller than its node's index (`operandsOf`).
   */
  const spansOf = (
    tree: FormulaTree,
    values: readonly Static[],
    parent: Int32Array,
    spanning: Uint8Array
  ): { spans: SheetSpan[]; anywhere: boolean } => {
    const n = tree.nodes.length;
    const needed = new Uint8Array(n);
    const roots: number[] = [];
    for (let i = n - 1; i >= 0; i -= 1) {
      const node = tree.nodes[i]!;
      const up = parent[i]!;
      // The top of a chain of reference operators over a dynamic range, or a span call outside
      // such a chain: the hull of the chain holds the cells of a call inside it.
      const chained = up >= 0 && spanning[up] === 1;
      const root = spanCall(node) ? !chained : spanning[i] === 1 && !chained;
      if (root) roots.push(i);
      if (!root && needed[i] === 0) continue;
      needed[i] = 1;
      // A static node gives its hull from its value.
      if (values[i]!.kind !== 'dynamic') continue;
      for (const child of passedOperands(node)) if (child != null) needed[child] = 1;
    }
    const hulls: (Hull | undefined)[] = [];
    const hullAt = (index: number | null | undefined): Hull =>
      index == null ? NO_CELLS : (hulls[index] ?? valueHull(values[index]!));
    for (let i = 0; i < n; i += 1) {
      if (needed[i] === 0 || values[i]!.kind !== 'dynamic') continue;
      const node = tree.nodes[i]!;
      if (node.kind === 'call') hulls[i] = callHull(node, hullAt);
      else if (node.kind === 'range' || node.kind === 'intersect' || node.kind === 'union')
        hulls[i] = operatorHull(node.kind, hullAt(node.left), hullAt(node.right));
    }
    const spans: SheetSpan[] = [];
    let anywhere = false;
    // The roots in node order.
    for (let r = roots.length - 1; r >= 0; r -= 1) {
      const hull = hullAt(roots[r]);
      if (hull.any) anywhere = true;
      else for (const [sheet, box] of hull.boxes) spans.push({ sheet, box });
    }
    return { spans, anywhere };
  };

  /**
   * The inputs of a tree, in the order of the formula text. One forward pass: each operand
   * index is smaller than its node's index (`operandsOf`). A static reference is an input when
   * no reference operator above it takes it whole.
   */
  const inputsOf = (
    tree: FormulaTree,
    cell: CellRef,
    locals?: ReadonlySet<number>
  ): {
    inputs: FormulaInput[];
    dynamicRanges: Uint8Array | undefined;
    spans: SheetSpan[];
    anywhere: boolean;
    structured: StructuredAreas | undefined;
  } => {
    const { sheet } = cell;
    const n = tree.nodes.length;
    const values: Static[] = [];
    const first: number[] = [];
    const parent = new Int32Array(n).fill(-1);
    const spanning = new Uint8Array(n);
    let dynamicRange = false;
    let calls = false;
    let structured: Map<FormulaNode, StructuredArea> | undefined;
    opaque = false;
    for (let i = 0; i < n; i += 1) {
      const node = tree.nodes[i]!;
      let start = node.start;
      for (const child of operandsOf(node)) {
        parent[child] = i;
        start = Math.min(start, first[child]!);
      }
      first.push(start);
      switch (node.kind) {
        case 'reference': {
          const at = sheetOf(node.sheet, sheet);
          const area = areaOf(node);
          values.push(
            at === null
              ? VALUE
              : {
                  kind: 'ref',
                  sheet: at,
                  areas: [node.sheet ? { ...area, prefix: node.sheet.raw } : area],
                }
          );
          break;
        }
        case 'name':
          values.push(locals?.has(i) ? DYNAMIC : nameTarget(node, sheet));
          break;
        case 'range':
        case 'intersect':
        case 'union':
          values.push(operator(node.kind, values[node.left]!, values[node.right]!));
          if (
            node.kind === 'range' &&
            (values[node.left]!.kind === 'dynamic' || values[node.right]!.kind === 'dynamic')
          ) {
            dynamicRange = true;
            spanning[i] = 1;
          } else if (spanning[node.left] === 1 || spanning[node.right] === 1) spanning[i] = 1;
          break;
        case 'call':
          values.push(DYNAMIC);
          if (spanCall(node)) calls = true;
          break;
        case 'structured': {
          const at = bindStructured(node.text, cell);
          // With no certain area in the source, the formula reads any cell.
          if (at) (structured ??= new Map()).set(node, at);
          else opaque = true;
          values.push(at ? { kind: 'ref', sheet: at.sheet, areas: [at.area] } : VALUE);
          break;
        }
        default:
          values.push(VALUE);
      }
    }
    const inputs: FormulaInput[] = [];
    for (let i = 0; i < n; i += 1) {
      const value = values[i]!;
      if (value.kind !== 'ref') continue;
      const up = parent[i]!;
      // A reference operator that gives a reference, or that stops, takes its operand whole.
      if (
        up >= 0 &&
        REFERENCE_OPERATORS.has(tree.nodes[up]!.kind) &&
        values[up]!.kind !== 'dynamic'
      )
        continue;
      inputs.push({ sheet: value.sheet, areas: value.areas, start: first[i]! });
    }
    // The order of the formula text (design D6, "Inputs"). Offsets are distinct.
    inputs.sort((a, b) => a.start - b.start);
    const { spans, anywhere } =
      dynamicRange || calls
        ? spansOf(tree, values, parent, spanning)
        : { spans: [], anywhere: false };
    return {
      inputs,
      dynamicRanges: dynamicRange ? spanning : undefined,
      spans,
      anywhere: anywhere || opaque,
      structured,
    };
  };

  return { inputsOf };
}

/**
 * Build the graph of the formulas of a source (design D6). Reads each formula once. A cap gives
 * `Limit` and no graph.
 */
export function buildFormulaGraph(
  source: CellSource,
  limits?: Partial<EngineLimits>
): { status: 'done'; graph: FormulaGraph; work: EngineWork } | Limit {
  const counter = new BuildCounter(resolveEngineLimits(limits));
  try {
    const reader = referenceBinder(source, counter);
    const formulas: GraphFormula[] = [];
    const positions = new Map<SheetId, Map<number, number>>();
    const lists = new Map<SheetId, Omit<SheetEntries, 'rangeIndex' | 'spanIndex'>>();
    const anywhere: number[] = [];
    let references = 0;
    const sheetEntries = (sheet: SheetId) => {
      let found = lists.get(sheet);
      if (!found) lists.set(sheet, (found = { cells: new Map(), ranges: [], spans: [] }));
      return found;
    };
    for (const place of source.formulas()) {
      counter.charge('formula-cells', 1);
      const id = formulas.length;
      const ref: CellRef = { sheet: place.sheet, row: place.row, col: place.col };
      let sheetPositions = positions.get(ref.sheet);
      if (!sheetPositions) positions.set(ref.sheet, (sheetPositions = new Map()));
      sheetPositions.set(cellKey(ref.row, ref.col), id);
      if (!place.available) {
        formulas.push({
          ref,
          available: false,
          type: null,
          tree: null,
          inputs: [],
          dynamicRanges: undefined,
        });
        continue;
      }
      // The work of the source for this read first, even when the read gives no formula.
      counter.charge(
        'build-code-units',
        source.pendingCodeUnits?.(ref.sheet, ref.row, ref.col) ?? 0
      );
      const cell = source.cell(ref.sheet, ref.row, ref.col);
      if (cell.kind !== 'formula') {
        formulas.push({
          ref,
          available: true,
          type: null,
          tree: null,
          inputs: [],
          dynamicRanges: undefined,
        });
        continue;
      }
      counter.charge('build-code-units', cell.text.length);
      const read = parseFormulaText(cell.text);
      const tree = read.ok ? read.tree : null;
      const {
        inputs,
        dynamicRanges,
        spans,
        anywhere: everyCell,
        structured,
      } = tree
        ? reader.inputsOf(tree, ref)
        : {
            inputs: [],
            dynamicRanges: undefined,
            spans: [],
            anywhere: false,
            structured: undefined,
          };
      for (const input of inputs) {
        const target = sheetEntries(input.sheet);
        for (const area of input.areas) {
          counter.charge('graph-references', 1);
          references += 1;
          if (area.top === area.bottom && area.left === area.right) {
            const key = cellKey(area.top, area.left);
            const readers = target.cells.get(key);
            if (readers) readers.push(id);
            else target.cells.set(key, [id]);
          } else {
            const { top, left, bottom, right } = area;
            target.ranges.push({ top, left, bottom, right, reader: id });
          }
        }
      }
      // The spans of the formula, and a reader of every cell (design D6, "Spans"): no edge.
      for (const { sheet, box } of spans) {
        counter.charge('graph-references', 1);
        const { top, left, bottom, right } = box;
        sheetEntries(sheet).spans.push({ top, left, bottom, right, reader: id });
      }
      if (everyCell) {
        counter.charge('graph-references', 1);
        anywhere.push(id);
      }
      formulas.push({
        ref,
        available: true,
        type: cell.type,
        tree,
        inputs,
        dynamicRanges,
        structured,
      });
    }
    // Each interval list sorted, with its skip index. Each inner node counts before the index
    // allocates it.
    const entries = new Map<SheetId, SheetEntries>();
    const order = (a: RangeEntry, b: RangeEntry) => compareAreas(a, b) || a.reader - b.reader;
    for (const [sheet, { cells, ranges, spans }] of lists) {
      ranges.sort(order);
      spans.sort(order);
      counter.charge('graph-references', innerNodes(ranges.length) + innerNodes(spans.length));
      const rangeIndex = buildAreaIndex(ranges);
      const spanIndex = buildAreaIndex(spans);
      entries.set(sheet, { cells, ranges, rangeIndex, spans, spanIndex });
    }
    const rank = fullRank(formulas, entries, () => counter.charge('graph-references', 1));
    return {
      status: 'done',
      graph: { formulas, positions, entries, references, anywhere, rank },
      work: counter.snapshot(),
    };
  } catch (error) {
    if (error instanceof CapReached) return { status: 'limit', cap: error.cap };
    throw error;
  }
}

/**
 * The readers of a cell by its entries, which are its edges: `step` counts before each reader of
 * a single-cell entry and each node of the skip index of the interval list that the lookup
 * reads (`graph-areas.ts`).
 */
function readersOf(
  entries: ReadonlyMap<SheetId, SheetEntries>,
  ref: CellRef,
  step: () => void,
  visit: (reader: number) => void
) {
  const sheet = entries.get(ref.sheet);
  if (!sheet) return;
  const readers = sheet.cells.get(cellKey(ref.row, ref.col));
  if (readers)
    for (let i = 0; i < readers.length; i += 1) {
      step();
      visit(readers[i]!);
    }
  visitAreas(sheet.ranges, sheet.rangeIndex, ref.row, ref.col, step, (entry) =>
    visit(entry.reader)
  );
}

/**
 * The formulas whose span holds a cell (design D6, "Spans"): no edge. `step` counts before each
 * node of the skip index that the lookup reads.
 */
function spanReadersOf(
  entries: ReadonlyMap<SheetId, SheetEntries>,
  ref: CellRef,
  step: () => void,
  visit: (reader: number) => void
) {
  const sheet = entries.get(ref.sheet);
  if (!sheet) return;
  visitAreas(sheet.spans, sheet.spanIndex, ref.row, ref.col, step, (entry) => visit(entry.reader));
}

/** A min-heap of formula indexes: the smallest index first. */
class IndexHeap {
  private readonly items: number[] = [];
  get size(): number {
    return this.items.length;
  }
  push(value: number): void {
    const items = this.items;
    items.push(value);
    let i = items.length - 1;
    while (i > 0) {
      const up = (i - 1) >>> 1;
      if (items[up]! <= value) break;
      items[i] = items[up]!;
      i = up;
    }
    items[i] = value;
  }
  pop(): number {
    const items = this.items;
    const top = items[0]!;
    const last = items.pop()!;
    if (items.length > 0) {
      let i = 0;
      for (;;) {
        const l = 2 * i + 1;
        if (l >= items.length) break;
        const r = l + 1;
        const c = r < items.length && items[r]! < items[l]! ? r : l;
        if (items[c]! >= last) break;
        items[i] = items[c]!;
        i = c;
      }
      items[i] = last;
    }
    return top;
  }
}

/** The result of `reachFormulas` (design D6). */
export interface Reach {
  readonly status: 'done';
  /** The reached cells to evaluate, in order. */
  readonly order: CellRef[];
  /** The reached cells in a cycle. */
  readonly circular: CellRef[];
  /** The other reached cells that refer to a cycle, directly or through other formulas. */
  readonly blocked: CellRef[];
  readonly steps: number;
}

/**
 * The formulas that a change of the `dirty` cells reaches: each formula cell in `dirty`, and
 * each formula that depends on one, directly or through other formulas (design D6). Its steps
 * count against the step cap of `limits`. A cap gives `Limit` and no result.
 */
export function reachFormulas(
  graph: FormulaGraph,
  dirty: Iterable<CellRef>,
  limits?: Partial<EngineLimits>
): Reach | Limit {
  const counter = new RunCounter(resolveEngineLimits(limits));
  try {
    return reach(graph, dirty, counter);
  } catch (error) {
    if (error instanceof CapReached) return { status: 'limit', cap: error.cap };
    throw error;
  }
}

function reach(graph: FormulaGraph, dirty: Iterable<CellRef>, counter: RunCounter): Reach {
  const step = () => counter.step();
  const reached = new Map<number, number>(); // formula index -> in-degree among reached cells
  const out = new Map<number, number[]>(); // formula index -> readers among reached cells
  const queue: number[] = [];
  const mark = (id: number) => {
    if (reached.has(id)) return;
    reached.set(id, 0);
    queue.push(id);
  };
  // A change to a cell reaches the formulas of its spans, and once the formulas that can read
  // any cell, with no edge (design D6, "Spans"): their results do not take part in the order.
  let everyCell = false;
  const spanReaders = (ref: CellRef) => {
    spanReadersOf(graph.entries, ref, step, mark);
    if (everyCell) return;
    everyCell = true;
    for (const id of graph.anywhere) {
      counter.step();
      mark(id);
    }
  };
  for (const ref of dirty) {
    counter.step();
    const id = formulaAt(graph, ref);
    if (id !== undefined) mark(id);
    // A formula cell in `dirty` gives its readers when the walk takes it.
    else {
      readersOf(graph.entries, ref, step, mark);
      spanReaders(ref);
    }
  }
  for (let head = 0; head < queue.length; head += 1) {
    const id = queue[head]!;
    const edges: number[] = [];
    out.set(id, edges);
    const ref = graph.formulas[id]!.ref;
    readersOf(graph.entries, ref, step, (reader) => {
      edges.push(reader);
      mark(reader);
      reached.set(reader, reached.get(reader)! + 1);
    });
    spanReaders(ref);
  }
  // The reached cells take the order of a full run (design D6), which the build gives: an
  // isolated run orders them as a full run does, and reads no formula outside the reach. A cell
  // with no place, which refers to a cycle outside the run, comes after them.
  const n = graph.formulas.length;
  const key = (id: number) => {
    const place = graph.rank[id]!;
    return place >= 0 ? place : n + id;
  };
  const byKey = new Map<number, number>();
  const heap = new IndexHeap();
  const ready = (id: number) => {
    const k = key(id);
    byKey.set(k, id);
    heap.push(k);
  };
  for (const [id, degree] of reached) if (degree === 0) ready(id);
  const order: CellRef[] = [];
  const done = new Set<number>();
  while (heap.size > 0) {
    counter.step();
    const id = byKey.get(heap.pop())!;
    done.add(id);
    order.push(graph.formulas[id]!.ref);
    for (const reader of out.get(id)!) {
      counter.step();
      const degree = reached.get(reader)! - 1;
      reached.set(reader, degree);
      if (degree === 0) ready(reader);
    }
  }
  const left: number[] = [];
  for (const id of reached.keys()) if (!done.has(id)) left.push(id);
  left.sort((a, b) => a - b);
  const cyclic = cycleCells(left, out, counter);
  const circular: CellRef[] = [];
  const blocked: CellRef[] = [];
  for (const id of left) (cyclic.has(id) ? circular : blocked).push(graph.formulas[id]!.ref);
  return { status: 'done', order, circular, blocked, steps: counter.steps };
}

/**
 * The place of each formula in the order of a full run (design D6): Kahn's algorithm over every
 * formula, with an explicit queue that takes the smallest formula index first. A formula in a
 * cycle, or one that refers to a cycle, has no place (-1). `step` counts before each formula
 * that it reads, each single-cell entry and each index node that it checks, each cell that it
 * initially queues or orders, and each edge. The spans give no edge.
 */
function fullRank(
  formulas: readonly GraphFormula[],
  entries: ReadonlyMap<SheetId, SheetEntries>,
  step: () => void
): Int32Array {
  const n = formulas.length;
  const out: number[][] = [];
  const degree = new Int32Array(n);
  for (let id = 0; id < n; id += 1) {
    step();
    const edges: number[] = [];
    readersOf(entries, formulas[id]!.ref, step, (reader) => {
      edges.push(reader);
      degree[reader]! += 1;
    });
    out.push(edges);
  }
  const rank = new Int32Array(n).fill(-1);
  const heap = new IndexHeap();
  for (let id = 0; id < n; id += 1)
    if (degree[id] === 0) {
      step();
      heap.push(id);
    }
  let next = 0;
  while (heap.size > 0) {
    step();
    const id = heap.pop();
    rank[id] = next;
    next += 1;
    for (const reader of out[id]!) {
      step();
      degree[reader]! -= 1;
      if (degree[reader] === 0) heap.push(reader);
    }
  }
  return rank;
}

/**
 * The cells of the cells left after the order that are in a cycle: a strongly connected set of
 * two or more cells, or a cell with an edge to itself. Tarjan's algorithm with explicit stacks;
 * each cell and each edge visited is one step.
 */
function cycleCells(
  left: readonly number[],
  out: ReadonlyMap<number, number[]>,
  counter: RunCounter
) {
  const inLeft = new Set(left);
  const index = new Map<number, number>();
  const low = new Map<number, number>();
  const onStack = new Set<number>();
  const stack: number[] = [];
  const cyclic = new Set<number>();
  let next = 0;
  for (const root of left) {
    if (index.has(root)) continue;
    const frames: { id: number; edge: number }[] = [];
    const open = (id: number) => {
      counter.step();
      index.set(id, next);
      low.set(id, next);
      next += 1;
      stack.push(id);
      onStack.add(id);
      frames.push({ id, edge: 0 });
    };
    open(root);
    while (frames.length > 0) {
      const frame = frames[frames.length - 1]!;
      const edges = out.get(frame.id)!;
      if (frame.edge < edges.length) {
        counter.step();
        const to = edges[frame.edge]!;
        frame.edge += 1;
        if (!inLeft.has(to)) continue;
        if (to === frame.id) cyclic.add(to);
        if (!index.has(to)) open(to);
        else if (onStack.has(to)) low.set(frame.id, Math.min(low.get(frame.id)!, index.get(to)!));
        continue;
      }
      frames.pop();
      if (frames.length > 0) {
        const up = frames[frames.length - 1]!.id;
        low.set(up, Math.min(low.get(up)!, low.get(frame.id)!));
      }
      if (low.get(frame.id) === index.get(frame.id)) {
        const set: number[] = [];
        let id: number;
        do {
          id = stack.pop()!;
          onStack.delete(id);
          set.push(id);
        } while (id !== frame.id);
        if (set.length > 1) for (const member of set) cyclic.add(member);
      }
    }
  }
  return cyclic;
}

/** The text of a cell reference, for tests and subjects (design D1). */
export const refText = (ref: CellRef): string => `${ref.sheet}!${formatCellRef(ref)}`;
