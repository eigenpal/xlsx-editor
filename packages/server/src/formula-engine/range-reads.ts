/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The references of the formula engine (design D4 of the change `workbook-formulas`, task 4.1):
// sheet prefixes, the reference operators of ECMA-376 Part 1, 18.17.2.2 (the range `:`, the
// union, and the intersection), the implicit intersection, the parameter kinds of 18.17.2.4,
// and the sparse range reads.
//
// - A reference names areas of one sheet and lists no cell. A range read takes the existing
//   cells of each area through `CellSource.cells`, one step for each position, so `SUM(A:A)`
//   reads the cells of column A that exist, never the rows of the grid. It stops at its first
//   unsupported input: an `unknown` cell, or a formula cell with no value to read.
// - A sheet prefix looks up `sheet(sheetNameKey(name))`. An undefined sheet is `#REF!`. An
//   unavailable sheet is `unavailable-sheet`, a prefix of two sheets is `sheet-range`, and a
//   workbook prefix is `external-reference` (all `outside-subset`, design D7). A reference
//   operator over two sheets is `sheet-range` too: a reference names cells of one sheet.
// - A structured reference gives the area that the graph bound (`structured.ts`), for the step of
//   its node. With no bound area it gives `structured-reference`, before any read of a cell.
// - Where one value is expected (18.17.2.4 leaves the first element or the implicit
//   intersection to the implementation), one area gives the implicit intersection: the cell in
//   the row or the column of the formula cell, or `#VALUE!`. Several areas give
//   `array-operation`. The measured record holds this reading for an operator on a range and for
//   a range result (`RangeOperatorInside`, `RangeResultOutside`, design D5).
// - In an argument that takes several values, an operator on a value of several cells is
//   evaluated element by element (18.17.2.4), which the engine does not calculate:
//   `array-operation`.
//
// A cell subject is its A1 reference, with the sheet prefix as the formula writes it when the
// cell is on another sheet than the formula (design D1).
import {
  MAX_COLS,
  MAX_ROWS,
  formatCellRef,
  sheetNameKey,
  type ReferenceToken,
  type SheetPrefix,
} from '@xlsx-editor.dev/core/store';
import type { FormulaNode } from '../formula/parser';
import {
  errorValue,
  unsupported,
  type OperandValue,
  type Unsupported,
} from '../formula/formula-values';
import type { RunCounter } from './engine-limits';
import type { AreaReader, Reference, ReferenceNode, ReferenceReader, StackValue } from './evaluate';
import { subjectText } from './reasons';
import type { CellArea, CellRef, CellSource, SheetId, SourceCell } from './source';

/** Whether a parameter takes one value or several values (18.17.2.4, design D4). */
export type ParameterKind = 'one' | 'many';

/** A formula cell as a source gives it. */
export type FormulaSourceCell = Extract<SourceCell, { kind: 'formula' }>;

/** A name node of the tree. */
export type NameNode = Extract<FormulaNode, { kind: 'name' }>;

/**
 * The work of the reads of one evaluation, for the work check `formula.sparse`: the cells that
 * one-value reads read, the positions that range reads took from the source, and the areas
 * that they visited.
 */
export interface ReadWork {
  cellReads: number;
  positions: number;
  areas: number;
}

export interface RangeReadOptions {
  /** Report even an empty area. A later write there changes a reader. */
  readonly observe?: (input: import('./graph').FormulaInput) => void;
  /** Distinguish a missing prerequisite from a settled refusal. */
  readonly pending?: (input: CellRef) => boolean;
  readonly source: CellSource;
  /** The formula cell. */
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
  readonly counter: RunCounter;
  /** The areas that the graph bound for the structured references of this formula. */
  readonly structured?: import('./graph').StructuredAreas | undefined;
  /** The value of a name (task 4.2, `names.ts`). */
  readonly name: (node: NameNode, reader: RangeReader) => StackValue;
  /**
   * The value of a formula cell input. A run gives the result of a reached cell here (design
   * D6). Without it, a formula cell reads its stored value, or `unknown-input`.
   */
  readonly input?: (
    ref: CellRef,
    cell: FormulaSourceCell,
    subject: string
  ) => OperandValue | Unsupported;
  /**
   * The value that `input` gives, or undefined for none, with no record of the read. A shared
   * scan reads cells before the call knows which one stops it. Without it, a scan asks `input`.
   */
  readonly peek?: (ref: CellRef, cell: FormulaSourceCell) => OperandValue | Unsupported | undefined;
}

/** The reference side of one evaluation, with the reads that functions use. */
export interface RangeReader extends ReferenceReader {
  readonly areas: AreaReader;
  readonly work: ReadWork;
  /** The sheet of a prefix, or the formula sheet with none; else its error or reason. */
  sheetOf(prefix: SheetPrefix | undefined): SheetId | OperandValue | Unsupported;
  /** The subject of a cell (design D1). */
  subject(sheet: SheetId, row: number, col: number, prefix?: string): string;
  /** The value of one cell. */
  read(sheet: SheetId, row: number, col: number, prefix?: string): OperandValue | Unsupported;
  /**
   * Visit each value of a value: each existing cell of a reference in sheet order, each item of
   * an array, or the value itself, with its row and column: in the sheet for a reference, in the
   * array for an array, 0 and 0 for one value. A visit that gives `false` stops the walk. Stops
   * at the first unsupported input and gives it.
   */
  values(
    value: StackValue,
    visit: (value: OperandValue, row: number, col: number) => unknown
  ): Unsupported | undefined;
}

/** `outside-subset` with a subject of design D7. */
const outside = (subject: Parameters<typeof unsupported>[1]) =>
  unsupported('outside-subset', subject);

/** The unsupported result of an element-by-element operation (design D4). */
export const ARRAY_OPERATION: Unsupported = outside('array-operation');

/** Whether a value holds more than one value: a reference of several cells or an array. */
export function isMultiValue(value: StackValue): boolean {
  if (value.kind === 'array') return value.items.length > 1;
  if (value.kind !== 'reference') return false;
  if (value.areas.length > 1) return true;
  const a = value.areas[0]!;
  return a.top !== a.bottom || a.left !== a.right;
}

/** The area of a reference token (18.17.2.3): a cell, a range, whole columns, or whole rows. */
export function areaOf(node: Pick<ReferenceToken, 'shape' | 'from' | 'to'>): CellArea {
  const { from, to, shape } = node;
  if (shape === 'columns') {
    const a = from.col!.index;
    const b = to!.col!.index;
    return { top: 0, bottom: MAX_ROWS - 1, left: Math.min(a, b), right: Math.max(a, b) };
  }
  if (shape === 'rows') {
    const a = from.row!.index;
    const b = to!.row!.index;
    return { top: Math.min(a, b), bottom: Math.max(a, b), left: 0, right: MAX_COLS - 1 };
  }
  const end = to ?? from;
  const r0 = from.row!.index;
  const c0 = from.col!.index;
  const r1 = end.row!.index;
  const c1 = end.col!.index;
  return {
    top: Math.min(r0, r1),
    left: Math.min(c0, c1),
    bottom: Math.max(r0, r1),
    right: Math.max(c0, c1),
  };
}

/** A union can name the same sheet with several spellings. Keep each with its own area. */
export function referenceArea(area: CellArea, prefix?: string): Reference['areas'][number] {
  return prefix === undefined ? area : { ...area, prefix };
}

/** The reference side of one evaluation (design D4). */
export function rangeReader(options: RangeReadOptions): RangeReader {
  const { source, counter } = options;
  const work: ReadWork = { cellReads: 0, positions: 0, areas: 0 };
  const subject = (sheet: SheetId, row: number, col: number, prefix?: string): string => {
    const ref = formatCellRef({ row, col });
    if (sheet === options.sheet) return ref;
    return subjectText(`${prefix ?? `${sheet}!`}${ref}`);
  };

  const inputOf = (sheet: SheetId, row: number, col: number, cell: SourceCell, prefix?: string) => {
    switch (cell.kind) {
      case 'unknown':
        return unsupported('unknown-input', subject(sheet, row, col, prefix));
      case 'formula': {
        const at = subject(sheet, row, col, prefix);
        if (options.input) return options.input({ sheet, row, col }, cell, at);
        return cell.stored ?? unsupported('unknown-input', at);
      }
      default:
        return cell;
    }
  };

  const read = (
    sheet: SheetId,
    row: number,
    col: number,
    prefix?: string
  ): OperandValue | Unsupported => {
    // One step for the read, and one for each code unit that the source processes for it.
    counter.step(1 + (source.pendingCodeUnits?.(sheet, row, col) ?? 0));
    options.observe?.({
      sheet,
      areas: [{ top: row, bottom: row, left: col, right: col }],
      start: 0,
    });
    work.cellReads += 1;
    return inputOf(sheet, row, col, source.cell(sheet, row, col), prefix);
  };

  const sheetOf = (prefix: SheetPrefix | undefined): SheetId | OperandValue | Unsupported => {
    if (!prefix) return options.sheet;
    if (prefix.book !== undefined) return outside('external-reference');
    if (prefix.sheets.length !== 1) return outside('sheet-range');
    const name = prefix.sheets[0]!;
    counter.step(name.length);
    const found = source.sheet(sheetNameKey(name));
    if (found === undefined) return errorValue('#REF!');
    if (!('id' in found)) return outside('unavailable-sheet');
    return found.id;
  };

  /** The references of two operands of one sheet, or what stops the operator. */
  const pair = (
    left: StackValue,
    right: StackValue
  ): { stop: OperandValue | Unsupported } | { a: Reference; b: Reference } => {
    // Keep an unsupported input, then propagate a real error before checking operand
    // types (18.17.2.2). With two errors the left error wins, as for scalar operators.
    if (left.kind === 'unsupported') return { stop: left };
    if (right.kind === 'unsupported') return { stop: right };
    if (left.kind === 'error') return { stop: left };
    if (right.kind === 'error') return { stop: right };
    if (left.kind !== 'reference' || right.kind !== 'reference')
      return { stop: errorValue('#VALUE!') };
    if (left.sheet !== right.sheet) return { stop: outside('sheet-range') };
    return { a: left, b: right };
  };

  const node = (n: ReferenceNode, operands: readonly StackValue[]): StackValue => {
    switch (n.kind) {
      case 'reference': {
        const sheet = sheetOf(n.sheet);
        if (typeof sheet !== 'string') return sheet;
        return { kind: 'reference', sheet, areas: [referenceArea(areaOf(n), n.sheet?.raw)] };
      }
      case 'name':
        return options.name(n, reader);
      case 'structured': {
        const at = options.structured?.get(n);
        if (!at) return outside('structured-reference');
        return { kind: 'reference', sheet: at.sheet, areas: [at.area] };
      }
      case 'range': {
        // 18.17.2.2: one reference to the cells between and inclusive of the two references.
        const both = pair(operands[0]!, operands[1]!);
        if ('stop' in both) return both.stop;
        // Each area of both operands is one step, before the operator reads them.
        counter.step(both.a.areas.length + both.b.areas.length);
        let { top, left, bottom, right } = both.a.areas[0]!;
        for (const areas of [both.a.areas, both.b.areas])
          for (const area of areas) {
            top = Math.min(top, area.top);
            left = Math.min(left, area.left);
            bottom = Math.max(bottom, area.bottom);
            right = Math.max(right, area.right);
          }
        const area = referenceArea({ top, left, bottom, right }, both.a.areas[0]!.prefix);
        return { kind: 'reference', sheet: both.a.sheet, areas: [area] };
      }
      case 'union': {
        // Each area stays, so a cell of two areas counts twice (`UnionOverlap`, design D5). The
        // union copies the areas of both operands: each is one step, before the copy.
        const both = pair(operands[0]!, operands[1]!);
        if ('stop' in both) return both.stop;
        counter.step(both.a.areas.length + both.b.areas.length);
        return {
          kind: 'reference',
          sheet: both.a.sheet,
          areas: [...both.a.areas, ...both.b.areas],
        };
      }
      case 'intersect': {
        // The cells common to both references; none is #NULL! (18.17.2.2, 18.17.3).
        const both = pair(operands[0]!, operands[1]!);
        if ('stop' in both) return both.stop;
        // Every pair needs a comparison, including the disjoint ones. Reserve the work
        // before building a list that could never fit in the remaining step budget.
        counter.step(both.a.areas.length * both.b.areas.length);
        const common: Reference['areas'][number][] = [];
        for (const a of both.a.areas)
          for (const b of both.b.areas) {
            const top = Math.max(a.top, b.top);
            const left = Math.max(a.left, b.left);
            const bottom = Math.min(a.bottom, b.bottom);
            const right = Math.min(a.right, b.right);
            if (top <= bottom && left <= right)
              common.push(referenceArea({ top, left, bottom, right }, a.prefix ?? b.prefix));
          }
        if (common.length === 0) return errorValue('#NULL!');
        return { kind: 'reference', sheet: both.a.sheet, areas: common };
      }
    }
  };

  const scalar = (reference: Reference): OperandValue | Unsupported => {
    if (reference.areas.length > 1) return ARRAY_OPERATION;
    const a = reference.areas[0]!;
    if (a.top === a.bottom && a.left === a.right)
      return read(reference.sheet, a.top, a.left, a.prefix);
    // The implicit intersection: the cell in the row or the column of the formula cell.
    if (a.left === a.right && options.row >= a.top && options.row <= a.bottom)
      return read(reference.sheet, options.row, a.left, a.prefix);
    if (a.top === a.bottom && options.col >= a.left && options.col <= a.right)
      return read(reference.sheet, a.top, options.col, a.prefix);
    return errorValue('#VALUE!');
  };

  const sheetError = (n: Extract<FormulaNode, { kind: 'error' }>): OperandValue | Unsupported => {
    if (n.code !== '#REF!') return unsupported('unreadable-formula');
    const sheet = sheetOf(n.sheet);
    return typeof sheet === 'string' ? errorValue('#REF!') : sheet;
  };

  /** The input of a stopped read: from the start of `area` through one cell, with its gaps. */
  const observeThrough = (
    sheet: SheetId,
    area: Reference['areas'][number],
    row: number,
    col: number
  ) =>
    options.observe?.({
      sheet,
      areas:
        col === area.right
          ? [{ ...area, bottom: row }]
          : [
              ...(row > area.top ? [{ ...area, bottom: row - 1 }] : []),
              { ...area, top: row, bottom: row, right: col },
            ],
      start: 0,
    });

  const areas: AreaReader = {
    scan(sheet, area, visit) {
      counter.step();
      work.areas += 1;
      for (const position of source.cells(sheet, area)) {
        const { row, col } = position;
        counter.step(1 + (source.pendingCodeUnits?.(sheet, row, col) ?? 0));
        work.positions += 1;
        const cell = position.input;
        const value =
          cell.kind === 'formula' && options.peek
            ? options.peek({ sheet, row, col }, cell)
            : inputOf(sheet, row, col, cell, area.prefix);
        if (value !== undefined && value.kind !== 'unsupported') {
          if (visit(row, col, value, true) === false) return;
          continue;
        }
        const waits = cell.kind === 'formula' && options.pending?.({ sheet, row, col }) === true;
        if (visit(row, col, undefined, !waits) === false) return;
      }
    },
    observe(sheet, area, row = area.bottom, col = area.right) {
      if (row === area.bottom && col === area.right)
        options.observe?.({ sheet, areas: [area], start: 0 });
      else observeThrough(sheet, area, row, col);
    },
    refuse(sheet, area, row, col) {
      counter.step(1 + (source.pendingCodeUnits?.(sheet, row, col) ?? 0));
      const cell = source.cell(sheet, row, col);
      const value = inputOf(sheet, row, col, cell, area.prefix);
      // As in `values`: a missing prerequisite schedules the whole area.
      if (cell.kind === 'formula' && options.pending?.({ sheet, row, col }))
        options.observe?.({ sheet, areas: [area], start: 0 });
      else observeThrough(sheet, area, row, col);
      return value.kind === 'unsupported'
        ? value
        : unsupported('unknown-input', subject(sheet, row, col, area.prefix));
    },
  };

  const values = (
    value: StackValue,
    visit: (value: OperandValue, row: number, col: number) => unknown
  ): Unsupported | undefined => {
    if (value.kind === 'unsupported') return value;
    if (value.kind === 'array') {
      for (let i = 0; i < value.items.length; i += 1) {
        counter.step();
        if (visit(value.items[i]!, Math.floor(i / value.cols), i % value.cols) === false)
          return undefined;
      }
      return undefined;
    }
    if (value.kind !== 'reference') {
      visit(value, 0, 0);
      return undefined;
    }
    for (const area of value.areas) {
      // An empty area still opens an iterator. Charge that lookup before calling the source.
      counter.step();
      work.areas += 1;
      for (const position of source.cells(value.sheet, area)) {
        const { row, col } = position;
        counter.step(1 + (source.pendingCodeUnits?.(value.sheet, row, col) ?? 0));
        work.positions += 1;
        const input = position.input;
        const v = inputOf(value.sheet, row, col, input, area.prefix);
        // A missing prerequisite can hide many later formulas. Schedule
        // the whole area provisionally so discovery does not take a pass
        // per cell. A settled refusal or a real match still stops early.
        if (
          v.kind === 'unsupported' &&
          input.kind === 'formula' &&
          options.pending?.({ sheet: value.sheet, row, col })
        ) {
          options.observe?.({ sheet: value.sheet, areas: [area], start: 0 });
          return v;
        }
        if (v.kind === 'unsupported' || visit(v, row, col) === false) {
          // An exact lookup can stop early (18.17.7.204 and 18.17.7.343).
          // Include gaps before the match. A later formula cannot create
          // a cycle through a key that the search never read.
          observeThrough(value.sheet, area, row, col);
          return v.kind === 'unsupported' ? v : undefined;
        }
      }
      options.observe?.({ sheet: value.sheet, areas: [area], start: 0 });
    }
    return undefined;
  };

  // Reading x:f (CT_CellFormula, 18.3.1.40) observes the position even
  // when it is blank. It never requests that cell's calculated value.
  function observeMetadata(sheet: SheetId, row: number, col: number) {
    counter.step(1 + (source.pendingCodeUnits?.(sheet, row, col) ?? 0));
    options.observe?.({
      sheet,
      areas: [{ top: row, left: col, bottom: row, right: col }],
      start: 0,
      metadata: true,
    });
    work.cellReads++;
  }
  const reader: RangeReader = {
    work,
    node,
    scalar,
    sheetError,
    sheetOf,
    subject,
    read,
    values,
    areas,
    order: source.order,
    phonetic(sheet, row, col) {
      observeMetadata(sheet, row, col);
      return source.phonetic?.(sheet, row, col, counter);
    },
    inspectFormula(sheet, row, col) {
      observeMetadata(sheet, row, col);
      return source.inspectFormula?.(sheet, row, col);
    },
  };
  return reader;
}
