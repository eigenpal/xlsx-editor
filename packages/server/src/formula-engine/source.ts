/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The read-only source of the formula engine (design D1 of the change `workbook-formulas`, task
// 3.2). The engine reads cells, sheets, and defined names only through a `CellSource`. It never
// reads the package, the store, a clock, or a global, and it never writes.
//
// A source reads `x:c` (`CT_Cell`, ECMA-376 Part 1, 18.3.1.4) and its `x:f` (`CT_CellFormula`,
// 18.3.1.40), whose text is an `ST_Formula` (18.18.35), a restriction of `ST_Xstring`
// (22.9.2.19): the source decodes its `_xHHHH_` escapes once. It reads `x:f/@t`
// (`ST_CellFormulaType`, 18.18.6) and `x:f/@ref` (`ST_Ref`, 18.18.62). Each cell inside the
// `@ref` of an array formula (18.17.2.7) or a data table, other than the cell that holds the
// `x:f`, is `unknown`, with or without an `x:c`: the engine does not calculate these ranges, so
// a read never gives 0 for a missing cell there. A shared formula child gives the text of its
// master, moved by its offset. The stored `x:v` (`ST_Xstring`, 18.3.1.96) of a formula cell is
// `stored`. A sheet name is `x:sheet/@name` (`CT_Sheet`, 18.2.19). Defined names are
// `x:definedName` (`CT_DefinedName`, 18.2.5), whose name and text are `ST_Xstring`, and a table
// name is `x:table/@displayName` (`CT_Table`, 18.5.1.2), which shares their namespace.
import type { CalculatedValue } from '../formula/formula-values';

/** The id of a sheet, chosen by the source. */
export type SheetId = string;

/** A cell: 0-based row and column. */
export interface CellRef {
  readonly sheet: SheetId;
  readonly row: number;
  readonly col: number;
}

/** A rectangle of cells, 0-based, with its edges. */
export interface CellArea {
  readonly top: number;
  readonly left: number;
  readonly bottom: number;
  readonly right: number;
}

/** The kind of a formula: `x:f/@t` (`ST_CellFormulaType`, 18.18.6). */
export type FormulaType = 'normal' | 'shared' | 'array' | 'dataTable';

/**
 * What a source gives for a cell: a value, an empty cell, a formula with its stored value, or
 * `unknown`. A date cell (`@t="d"`) gives its serial date-time (18.17.4.1) as a number, or
 * `unknown`. A value that the source cannot read is `unknown`, never a guess.
 */
export type SourceCell =
  | CalculatedValue
  | { readonly kind: 'empty' }
  | {
      readonly kind: 'formula';
      /** The formula text without `=`; for a shared formula child, its moved text. */
      readonly text: string;
      readonly type: FormulaType;
      /** The stored `x:v`, or null when the cell has none. */
      readonly stored: CalculatedValue | null;
    }
  | { readonly kind: 'unknown' };

/** The place of a formula cell. `available` is false on a sheet that the source cannot give. */
export interface FormulaCell extends CellRef {
  readonly available: boolean;
}

/** What a name is: a defined name with its text, a table name, or two names of one key. */
export type NameInput =
  | { readonly kind: 'defined'; readonly text: string }
  | { readonly kind: 'table' }
  | { readonly kind: 'ambiguous' };

/** Sheet rows, 0-based and inclusive. */
export type RowSpan = readonly [first: number, last: number];

/** The place of one worksheet table (`x:table`, `CT_Table`, 18.5.1.2) in its sheet. */
export interface TableInput {
  readonly sheet: SheetId;
  /** `x:table/@ref`, with the header row and the totals row. */
  readonly area: CellArea;
  /** Each row area that the table shows, or undefined for one that it does not have. */
  readonly header: RowSpan | undefined;
  readonly data: RowSpan | undefined;
  readonly totals: RowSpan | undefined;
  /**
   * The sheet column of a caption (`x:tableColumn/@name`, `CT_TableColumn`, 18.5.1.3), by
   * `sheetNameKey`: null for two captions of one key, and undefined for none.
   */
  column(key: string): number | null | undefined;
}

/** A sheet by its key: its id, unavailable (two sheets of one key, or one the source cannot give), or none. */
export type SheetLookup = { readonly id: SheetId } | { readonly unavailable: true } | undefined;

/** Workbook order includes each x:sheet in x:sheets (CT_Sheets, 18.2.20), including hidden sheets. */
export interface SheetOrder {
  readonly count: number;
  position(sheet: SheetId): number | undefined;
  /** Missing gives undefined, ambiguous gives null. */
  named(key: string): number | null | undefined;
}

/** No formula gives null. Refuse an unknown cell. Never pass a cached result here. */
export type FormulaInspection =
  | { readonly type: FormulaType; readonly text: string; readonly protected: boolean }
  | null
  | undefined;

/**
 * The read-only source of a run (design D1). Indexes are 0-based.
 *
 * - `sheet` and `name` take a key of `sheetNameKey` (`@xlsx-editor.dev/core/store`). A `null`
 *   scope is the workbook scope. The source never picks one of two sheets or names of one key.
 * - `cells` gives the existing cells of an area in sheet order (row, then column), lazily, and
 *   never iterates the grid. It includes the positions with no `x:c` inside the `@ref` of an
 *   array formula or a data table, as `unknown`. Defer the value read until the caller
 *   accesses `input`, so it can reserve a step before resolving the position.
 * - `formulas` gives the place of every formula cell of every sheet, in sheet order. Each call
 *   gives a new iterable.
 */
export interface CellSource {
  readonly order?: SheetOrder | undefined;
  inspectFormula?(sheet: SheetId, row: number, col: number): FormulaInspection;
  phonetic?(
    sheet: SheetId,
    row: number,
    col: number,
    counter: import('./engine-limits').RunCounter
  ): string | undefined;
  sheet(key: string): SheetLookup;
  cell(sheet: SheetId, row: number, col: number): SourceCell;
  cells(
    sheet: SheetId,
    area: CellArea
  ): Iterable<{ readonly row: number; readonly col: number; readonly input: SourceCell }>;
  name(key: string, scope: SheetId | null): NameInput | undefined;
  /**
   * The table of a display name, by `sheetNameKey`, or undefined when no table of that name has
   * one certain place. A source without tables gives no such function. The first read lists the
   * tables, and `step` counts each one.
   */
  table?(key: string, step?: () => void): TableInput | undefined;
  formulas(): Iterable<FormulaCell>;
  /** A connected build also counts work before or between positions, including excluded cells. */
  formulaSteps?(): Iterable<FormulaCell | undefined>;
  /**
   * The code units that the next read of a cell processes before it gives the cell: the text of
   * a formula that the source makes on that read, such as the master formula that it moves to a
   * shared child (18.3.1.40). 0 or absent for a cell with no such work, and after that read. The
   * engine charges these units before it reads the cell, whatever the read gives.
   */
  pendingCodeUnits?(sheet: SheetId, row: number, col: number): number;
}

/** Whether a cell is inside an area. */
export const inArea = (area: CellArea, row: number, col: number): boolean =>
  row >= area.top && row <= area.bottom && col >= area.left && col <= area.right;
