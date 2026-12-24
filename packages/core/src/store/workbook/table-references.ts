// The tables that formula text can name, for a reader that binds structured references. It reads
// the table index (`table-index.ts`) and writes nothing.
//
// ECMA-376 Part 1, 18.5.1.2: `x:table/@displayName` (`CT_Table`) "shall be used in formula
// references", and it is unique among the display names and the defined names of the workbook.
// `@ref` includes the totals row when it shows. 18.5.1.3: `x:tableColumn/@name`
// (`CT_TableColumn`) is the caption that formulas use, and it is unique in its table.
//
// A table is in the list only when its place and its captions have one meaning. A problem of a
// format or of a filter moves no row and no column, so it does not remove the table. Any other
// problem does. A table part that the index cannot read can have any name and can cover any cell,
// so then there is no list at all. A table part with Markup Compatibility content among its columns
// (ECMA-376 Part 3, 7.5) can give another reader other columns, so it is not listed. A caller
// refuses a reference to a table that is not listed.

import { partOf, type XlsxPackage } from '../package/package.ts';
import { unlistedTableProblem } from '../table-edit/resolve.ts';
import { tablePartPlace } from './table-definition.ts';
import { workbookTables, type TableProblemCode, type TableRange } from './table-index.ts';
import { workbookIndex } from './workbook-index.ts';

/** Sheet rows or columns, zero-based and inclusive. */
export type TableSpan = readonly [first: number, last: number];

/** One worksheet table as a formula can name it. */
export interface ReferenceTable {
  /** `x:table/@displayName`, with its `ST_Xstring` escapes decoded. */
  readonly displayName: string;
  /** The position of its worksheet in `x:sheets`. */
  readonly sheet: number;
  readonly partName: string;
  /** Zero-based `[top, left, bottom, right]`, with the header row and the totals row. */
  readonly range: TableRange;
  /** Each row area that the table shows. A table can hide its header or its totals row. */
  readonly headerRows?: TableSpan;
  readonly dataRows?: TableSpan;
  readonly totalsRows?: TableSpan;
  /**
   * `x:tableColumn/@name` from left to right, one for each column of the range. Each is a
   * different text, but two can differ only in case. A reader that compares without case
   * (18.17.2.5) refuses such a pair.
   */
  readonly columns: readonly string[];
}

/** The problems that change no cell of a table and no caption: formats, styles and filters. */
const HARMLESS: ReadonlySet<TableProblemCode> = new Set<TableProblemCode>([
  'unknown-cell-style',
  'dxf-out-of-range',
  'bad-filter-ref',
  'bad-filter-column',
  'filter-outside-table',
  'filter-not-on-header',
  'unknown-filter-criterion',
  'sheet-filter-meets-table',
]);

/**
 * The tables that formula text can name, or undefined when a table part of the workbook cannot be
 * read. Only a table over worksheet cells is listed (`ST_TableType`, 18.18.78), with at most one
 * header row and one totals row, and not while it shows its insert row (18.5.1.2). Never throws.
 */
export function referenceTables(pkg: XlsxPackage): readonly ReferenceTable[] | undefined {
  const { sheets, problems } = workbookTables(pkg);
  const refused = new Set<string>();
  for (const { code, partName } of problems)
    if (code !== 'duplicate-table-id' && partName) refused.add(partName);
  // Two tables of one display name: neither is the owner of the name.
  const names = new Map<string, number>();
  for (const sheet of sheets) {
    if (unlistedTableProblem(sheet)) return undefined;
    for (const { code, partName } of sheet.problems)
      if (!HARMLESS.has(code) && partName) refused.add(partName);
    for (const { displayName, partName } of sheet.tables) {
      const part = partOf(pkg, partName);
      if (!part || tablePartPlace(part)?.ambiguous) refused.add(partName);
      const key = displayName.toUpperCase();
      names.set(key, (names.get(key) ?? 0) + 1);
    }
  }
  const worksheets = (workbookIndex(pkg)?.sheets ?? []).filter(
    (entry) => entry.kind === 'worksheet' && entry.partName
  );
  return sheets.flatMap(({ tables }, i) =>
    tables
      .filter(
        (t) =>
          !refused.has(t.partName) &&
          names.get(t.displayName.toUpperCase()) === 1 &&
          !t.overlaps &&
          !t.insertRow &&
          t.tableType === 'worksheet' &&
          t.headerRowCount <= 1 &&
          t.totalsRowCount <= 1
      )
      .map((t) => ({
        displayName: t.displayName,
        sheet: worksheets[i]!.index,
        partName: t.partName,
        range: t.range,
        ...(t.headerRows ? { headerRows: t.headerRows } : {}),
        ...(t.dataRows ? { dataRows: t.dataRows } : {}),
        ...(t.totalsRows ? { totalsRows: t.totalsRows } : {}),
        columns: t.columns.map((column) => column.name),
      }))
  );
}
