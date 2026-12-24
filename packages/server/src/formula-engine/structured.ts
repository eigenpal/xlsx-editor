/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// The cells of a structured reference such as `Sales[Qty]` or `Sales[[#This Row],[Qty]]`. The
// graph binds each reference once and keeps its area. The evaluator takes that area, so an edge
// always names the cells that a read takes, and an evaluation never reads the text again. The
// binder reads the table definition only, never a cell.
//
// ECMA-376 Part 1:
// - `x:table/@displayName` (`CT_Table`, 18.5.1.2) is the name that formulas use, and
//   `x:tableColumn/@name` (`CT_TableColumn`, 18.5.1.3) is the caption that they use. Names
//   compare without case (18.17.2.5).
// - `x:table/@ref` includes the header row and a totals row that shows (18.5.1.2). The rows
//   between them hold the records.
// - A calculated column formula reads the columns of its table "on the same row of the table as
//   the cell that the formula resides in" (`CT_TableFormula`, 18.5.1.1).
//
// The grammar of 18.17.2 does not define the bracketed items. The committed fixture
// `table-preview` holds the forms with a table name, `[#This Row]` and one column. The reader of
// core (`structuredItems`) reads the text, and only these selections bind:
//
// | Rows | Cells |
// | --- | --- |
// | none, or `#Data` | the records |
// | `#This Row`, or `@` | the record in the row of the formula |
// | `#Headers`, `#Totals` | that row, when the table shows it |
// | `#Headers` or `#Totals`, with `#Data` | both areas, which touch |
// | `#All` | the complete table range |
//
// The column part is one column, one range of columns, or nothing for each column. Every other
// form gives undefined, and the caller refuses it as `structured-reference`: no table name, an
// unknown or repeated name, an area that the table does not have, a current row outside the
// records or on another sheet, and items in another order. No standard text gives an error value
// for these, so the engine never guesses one.
//
// Each record of a calculated column holds the same text. So a binder reads a distinct text once
// and then places its current row for each formula. Its results are valid for one source only.
import { sheetNameKey, structuredItems, type SpecItem } from '@xlsx-editor.dev/core/store';
import type { CellArea, CellRef, CellSource, RowSpan, SheetId, TableInput } from './source';

/** The place of a structured reference: one area of one sheet. */
export interface StructuredArea {
  readonly sheet: SheetId;
  readonly area: CellArea;
}

/** The rows that the `#` items select, or undefined for a selection with no certain rows. */
function rowsOf(table: TableInput, items: readonly string[]): RowSpan | 'current' | undefined {
  const { header, data, totals, area } = table;
  switch (items.join()) {
    case '':
    case '#DATA':
      return data;
    case '#THIS ROW':
      return data && 'current';
    case '#HEADERS':
      return header;
    case '#TOTALS':
      return totals;
    case '#HEADERS,#DATA':
    case '#DATA,#HEADERS':
      return header && data && [header[0], data[1]];
    case '#DATA,#TOTALS':
    case '#TOTALS,#DATA':
      return data && totals && [data[0], totals[1]];
    case '#ALL':
      return [area.top, area.bottom];
    default:
      return undefined;
  }
}

/**
 * The one column that a caption names. Core keeps a caption with outer spaces in both readings.
 * Two columns for the two readings, or for one key, leave the reference uncertain.
 */
function columnOf(table: TableInput, name: string, padded: string | undefined): number | undefined {
  let found: number | undefined;
  for (const text of padded === undefined ? [name] : [name, padded]) {
    const column = table.column(sheetNameKey(text));
    if (column === null || (column !== undefined && found !== undefined)) return undefined;
    found ??= column;
  }
  return found;
}

function columnsOf(table: TableInput, item: SpecItem | undefined): RowSpan | undefined {
  if (!item) return [table.area.left, table.area.right];
  if (item.kind === 'special') return undefined;
  const from =
    item.kind === 'column'
      ? columnOf(table, item.name, item.padded)
      : columnOf(table, item.from, item.fromPadded);
  const to = item.kind === 'column' ? from : columnOf(table, item.to, item.toPadded);
  if (from === undefined || to === undefined) return undefined;
  return [Math.min(from, to), Math.max(from, to)];
}

/**
 * A special item with a letter outside ASCII. Case folding can map such a letter to an ASCII one.
 * An escaped bracket is part of a caption (`structuredItems`). Each scan stops at the next
 * bracket, so the test reads the text once.
 */
const OTHER_SPECIAL = /(?<!')\[\s*#[^[\]]*[^\x00-\x7f]/;

/** The most distinct texts that a binder keeps. It reads and charges any other text again. */
const MAX_TEXTS = 1024;

/** What a text names in every cell: a fixed area, or some columns of the current record. */
type Selection =
  | { readonly kind: 'fixed'; readonly at: StructuredArea }
  | { readonly kind: 'record'; readonly table: TableInput; readonly columns: RowSpan };

function selectionOf(
  lookup: NonNullable<CellSource['table']>,
  text: string,
  open: number
): Selection | undefined {
  const table = lookup(sheetNameKey(text.slice(0, open)));
  if (!table) return undefined;
  const items = structuredItems(text.slice(open));
  if (!items || OTHER_SPECIAL.test(text)) return undefined;
  const special: string[] = [];
  for (const item of items) {
    if (item.kind !== 'special') break;
    special.push(item.name);
  }
  if (items.length > special.length + 1) return undefined;
  const rows = rowsOf(table, special);
  const columns = columnsOf(table, items[special.length]);
  if (!rows || !columns) return undefined;
  if (rows === 'current') return { kind: 'record', table, columns };
  const area = { top: rows[0], bottom: rows[1], left: columns[0], right: columns[1] };
  return { kind: 'fixed', at: { sheet: table.sheet, area } };
}

/**
 * Bind the structured references of one source. The result gives the area of a text for a formula
 * in `cell`, or undefined when the reference does not name certain cells. `spend` takes the code
 * units of a text before the binder reads its items. A known text needs one lookup, and the
 * caller already paid for the formula that holds it.
 */
export function structuredBinder(
  source: Pick<CellSource, 'table'>,
  spend: (units: number) => void
): (text: string, cell: CellRef) => StructuredArea | undefined {
  const known = new Map<string, Selection | undefined>();
  return (text, cell) => {
    let selection = known.get(text);
    if (!selection && !known.has(text)) {
      const open = text.indexOf('[');
      // A reference with no table name takes its table from its place. It stays outside the subset.
      if (open <= 0 || !source.table) return undefined;
      spend(text.length);
      selection = selectionOf((key) => source.table!(key), text, open);
      if (known.size < MAX_TEXTS) known.set(text, selection);
    }
    if (!selection) return undefined;
    if (selection.kind === 'fixed') return selection.at;
    const { table, columns } = selection;
    const [first, last] = table.data!;
    // The record in the row of the formula (18.5.1.1).
    if (cell.sheet !== table.sheet || cell.row < first || cell.row > last) return undefined;
    return {
      sheet: table.sheet,
      area: { top: cell.row, bottom: cell.row, left: columns[0], right: columns[1] },
    };
  };
}
