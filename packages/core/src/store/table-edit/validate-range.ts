// The range that a table edit gives a table (change `workbook-table-editing`, task 2.1). It reads
// and writes nothing.
//
// The format, ECMA-376 Part 1:
// - `x:table/@ref` (`ST_Ref`, 18.18.62) is the range of the table, its header and totals rows
//   included (18.5.1.2). A table has a header row and at least one data row here: an edit of 2.1
//   never makes a table without records.
// - Two tables never share a cell (18.5.1.2 gives each table its own range; the index marks a
//   shared cell as ambiguous). A table never meets a merged range (`x:mergeCell`, 18.3.1.54),
//   an array or data table formula range (`x:f/@t` and `@ref`, 18.3.1.40, `ST_CellFormulaType`,
//   18.18.6), the sheet filter (`x:worksheet/x:autoFilter`, 18.3.1.2), or the location of a
//   pivot table of the sheet (`x:location`, `CT_Location`, 18.10.1.49, in a Pivot Table part,
//   12.3.11). A merged range or a sheet filter in Markup Compatibility content counts too
//   (`wrapped-content.ts`).
// - The grid limits of 18.17.5.1: rows 1 to 1,048,576 and columns A to XFD.
//
// Each check reads what the sheet holds: the tables of its index, its parsed merge list, its
// array formula masters, its filter, and the pivot table parts that it relates. A part that the
// check cannot read refuses, because the range that it would give is not known. No check walks
// the cells of the range that it names: `emptyRowsRejection` visits the rows of the range that
// hold cells, through the sheet index, and the cells of each such row inside the range.

import { MAX_COLS, MAX_ROWS, columnLetters } from '../cell-ref.ts';
import { partOf, relationshipsOf, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import type { Element, XmlPart } from '../package/tree.ts';
import { NS } from '../package/namespaces.ts';
import { PIVOT_RELS } from '../pivot/pivot-parts.ts';
import { reportOf } from '../pivot/pivot-report.ts';
import { arrayFormulaIn, arrayRangeCount, holdsWrappedValue } from '../store/cells.ts';
import { mergedRefMeeting } from '../store/merge-cells.ts';
import type { OpRejection } from '../store/ops.ts';
import { cellRowsBetween, sheetIndex, type SheetIndex } from '../workbook/sheet-index.ts';
import { rangesMeet } from '../workbook/table-definition.ts';
import { sheetTables, tableRange, type TableRange } from '../workbook/table-index.ts';
import { workbookIndex } from '../workbook/workbook-index.ts';
import { unlistedTableProblem } from './resolve.ts';
import type { ResolvedTable } from './table-op-types.ts';
import { wrappedFilters, wrappedMerges } from './wrapped-content.ts';
import { countValidationWork } from './validate-work.ts';

// Defined as `true` in the package build, so each work probe below is dead code there
// (`validate-work.ts`).
declare const __XLSX_SHIPPING__: true | undefined;

/** `B7` for a 0-based cell; `?` for a coordinate outside the grid, so a label never throws. */
export const cellText = (row: number, col: number): string =>
  Number.isInteger(row) &&
  Number.isInteger(col) &&
  row >= 0 &&
  col >= 0 &&
  row < MAX_ROWS &&
  col < MAX_COLS
    ? `${columnLetters(col + 1)}${row + 1}`
    : '?';

/** `Sheet!A1:B2`, or `Sheet!A1` for one cell, for a subject that a user reads. */
export function rangeLabel(sheet: string, r: TableRange): string {
  const from = cellText(r[0], r[1]);
  const to = cellText(r[2], r[3]);
  return `${sheet}!${from === to ? from : `${from}:${to}`}`;
}

/** The name of the sheet whose part is `sheetPart`, or the part name. */
export function sheetLabel(pkg: XlsxPackage, sheetPart: string): string {
  return workbookIndex(pkg)?.sheets.find((s) => s.partName === sheetPart)?.name ?? sheetPart;
}

const inGrid = (r: TableRange): boolean =>
  r.every((n) => Number.isInteger(n) && n >= 0) &&
  r[0] <= r[2] &&
  r[1] <= r[3] &&
  r[2] < MAX_ROWS &&
  r[3] < MAX_COLS;

/** The worksheet part, with an index that has no problem, or a rejection. */
function worksheet(
  pkg: XlsxPackage,
  sheetPart: string,
  sheet: string
): OpRejection | { readonly part: XmlPart; readonly index: SheetIndex } {
  const part = xmlPartOf(pkg, sheetPart);
  if (!part || part.root.kind !== 'worksheet')
    return { code: 'unknown-sheet', detail: `${sheetPart} is not a worksheet`, subject: sheet };
  const index = sheetIndex(part);
  const problem = index.problems[0];
  if (problem)
    return {
      code: 'invalid-sheet',
      detail: `${sheet}: ${problem.code} at ${problem.at ?? '?'}`,
      subject: sheet,
    };
  return { part, index };
}

/**
 * Why a table cannot take the range `range` of the sheet `sheetPart`, or undefined. `except` is
 * the table that a resize changes: it does not count as another table, and the resize keeps its
 * header row and its left column and leaves room for its header, totals and one record.
 */
export function tableRangeRejection(
  pkg: XlsxPackage,
  sheetPart: string,
  range: TableRange,
  except?: ResolvedTable
): OpRejection | undefined {
  const sheet = sheetLabel(pkg, sheetPart);
  if (!inGrid(range))
    return { code: 'table-range-invalid', detail: 'the range is outside the grid', subject: sheet };
  const label = rangeLabel(sheet, range);
  const rows = range[2] - range[0] + 1;
  if (except) {
    const [top, left] = except.info.range;
    if (range[0] !== top || range[1] !== left)
      return {
        code: 'table-range-invalid',
        detail: 'a resize keeps the header row and the left column of the table',
        subject: label,
      };
    const least = except.info.headerRowCount + except.info.totalsRowCount + 1;
    if (rows < least)
      return {
        code: 'table-range-invalid',
        detail: `the table needs at least ${least} rows`,
        subject: label,
      };
  } else if (rows < 2)
    return {
      code: 'table-range-invalid',
      detail: 'a table needs a header row and at least one record',
      subject: label,
    };
  const ws = worksheet(pkg, sheetPart, sheet);
  if ('code' in ws) return ws;

  const tables = sheetTables(pkg, sheetPart);
  const unlisted = unlistedTableProblem(tables);
  if (unlisted)
    return {
      code: 'table-unverified',
      detail: `${sheet}: a table part is not read (${unlisted.code})`,
      subject: sheet,
    };
  for (const t of tables.tables) {
    if (t.partName === except?.info.partName) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('rangeTablesCompared');
    if (rangesMeet(range, t.range))
      return {
        code: 'table-overlap',
        detail: `${t.partName}: the table meets ${label}`,
        subject: t.displayName,
      };
  }
  const merged = mergedRefMeeting(ws.part.root, range);
  if (merged !== undefined)
    return {
      code: 'table-overlap',
      detail: `the merged range ${merged} meets ${label}`,
      subject: `${sheet}!${merged}`,
    };
  // A merged range or a sheet filter in Markup Compatibility content (`wrapped-content.ts`). One
  // whose range does not read can meet any cell.
  for (const [kind, refs] of [
    ['merged range', wrappedMerges(ws.part.root)],
    ['sheet filter', wrappedFilters(ws.part.root)],
  ] as const)
    for (const ref of refs) {
      const box = tableRange(ref);
      if (!box || rangesMeet(range, box))
        return {
          code: 'table-overlap',
          detail: box
            ? `the ${kind} ${ref} in an alternate form meets ${label}`
            : `${sheet}: the range of a ${kind} in an alternate form does not read`,
          subject: box ? rangeLabel(sheet, box) : sheet,
        };
    }
  const arrays = arrayRangeCount(ws.part);
  if (arrays.unreadable > 0)
    return {
      code: 'table-overlap',
      detail: `${sheet}: an array or data table formula range does not read, so it can meet any cell`,
      subject: sheet,
    };
  const array = arrayFormulaIn(ws.part, range[0], range[1], range[2], range[3]);
  if (array !== undefined)
    return {
      code: 'table-overlap',
      detail: `the formula range ${array} meets ${label}`,
      subject: `${sheet}!${array}`,
    };
  const filter = tables.filter;
  if (filter && (!filter.range || rangesMeet(range, filter.range)))
    return {
      code: 'table-overlap',
      detail: filter.range
        ? `the sheet filter meets ${label}`
        : 'the sheet filter range does not read',
      subject: filter.range ? rangeLabel(sheet, filter.range) : sheet,
    };
  for (const rel of relationshipsOf(pkg, sheetPart)) {
    if (rel.type !== PIVOT_RELS.table) continue;
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('rangePivotsCompared');
    const part = rel.external ? undefined : partOf(pkg, rel.target);
    const read = part ? reportOf(pkg, part) : undefined;
    const box = read && 'parsed' in read ? read.parsed.location?.box : undefined;
    if (!box)
      return {
        code: 'table-overlap',
        detail: `${sheet}: the location of the pivot table ${rel.target ?? rel.id} does not read`,
        subject: sheet,
      };
    if (rangesMeet(range, box))
      return {
        code: 'table-overlap',
        detail: `the pivot table ${rel.target} meets ${label}`,
        subject: rangeLabel(sheet, box),
      };
  }
  return undefined;
}

/** Whether a cell holds a value or a formula: `x:f`, `x:v`, `x:is` (18.3.1.4), or a wrapped one. */
function holdsContent(cell: Element): boolean {
  for (const n of cell.children)
    if (
      n.type === 'element' &&
      n.ns === NS.x &&
      (n.local === 'f' || n.local === 'v' || n.local === 'is')
    )
      return true;
  return holdsWrappedValue(cell);
}

/** The first index of the ascending `cols` whose column is at least `col`. */
function firstAtLeast(cols: Int32Array, col: number): number {
  let lo = 0;
  let hi = cols.length;
  while (lo < hi) {
    const mid = (lo + hi) >>> 1;
    if (cols[mid]! < col) lo = mid + 1;
    else hi = mid;
  }
  return lo;
}

/**
 * Why rows cannot be appended over `range` of the sheet `sheetPart`, or undefined: a cell of the
 * range that holds a value or a formula. A cell with a format only is empty. The work is the rows
 * of the range that hold cells, and the cells of each such row inside the range.
 */
export function emptyRowsRejection(
  pkg: XlsxPackage,
  sheetPart: string,
  range: TableRange
): OpRejection | undefined {
  const sheet = sheetLabel(pkg, sheetPart);
  if (!inGrid(range))
    return { code: 'table-range-invalid', detail: 'the range is outside the grid', subject: sheet };
  const ws = worksheet(pkg, sheetPart, sheet);
  if ('code' in ws) return ws;
  const rows = cellRowsBetween(ws.index, range[0], range[2]);
  if (!rows)
    return {
      code: 'invalid-sheet',
      detail: `${sheet}: the sheet index is not available`,
      subject: sheet,
    };
  for (const record of rows) {
    if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('appendRowsVisited');
    for (let i = firstAtLeast(record.cols, range[1]); i < record.cols.length; i += 1) {
      if (record.cols[i]! > range[3]) break;
      if (typeof __XLSX_SHIPPING__ === 'undefined') countValidationWork('appendCellsRead');
      const cell = record.byCol[i]!;
      if (holdsContent(cell.el))
        return {
          code: 'table-range-invalid',
          detail: 'the rows to append hold a value or a formula',
          subject: `${sheet}!${cellText(cell.row, cell.col)}`,
        };
    }
  }
  return undefined;
}
