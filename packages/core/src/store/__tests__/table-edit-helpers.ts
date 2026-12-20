// Shared fixtures of the table op tests (change `workbook-table-editing`, task 2.1): a workbook
// with one table, readers of cells and parts, and a set of test checks (`TableChecks`). The test
// checks are small and exact so that the tests of the ops and of the guard do not depend on the
// production checks (`table-edit/validate-*.ts`), which have their own tests.

import {
  buildXlsx,
  c,
  row,
  type FixtureWorkbook,
} from '../../../../../scripts/fixtures/builder.ts';
import { TABLE_CONTENT_TYPE } from '../../../../../scripts/fixtures/table-cases.ts';
import { readXlsx, xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { attr, child, textOf } from '../package/query.ts';
import { plainText } from '../store/shared-strings.ts';
import { decodeXstring } from '../workbook/xstring.ts';
import { cellKey, sheetIndex } from '../workbook/sheet-index.ts';
import { sharedStringItems, sheetByName, workbookIndex } from '../workbook/workbook-index.ts';
import { sheetTables, type TableInfo } from '../workbook/table-index.ts';
import type { OpRejection } from '../store/ops.ts';
import type { ResolvedTable, TableChange, TableChecks } from '../table-edit/table-op-types.ts';

export const TABLE_REL =
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships/table';
const NS = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
const enc = new TextEncoder();

/** The part of the table `Fruit` at `A1:B3`, with column ids 1 and 5. */
export const fruitXml = (extra = '', ref = 'A1:B3', columns = '') =>
  `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<table xmlns="${NS}" id="3" name="Fruit" displayName="Fruit" ref="${ref}"${extra}>` +
  `<autoFilter ref="${ref}"/><tableColumns count="${columns ? 3 : 2}"><tableColumn id="1" name="Item"/>` +
  `<tableColumn id="5" name="Qty"/>${columns}</tableColumns>` +
  '<tableStyleInfo name="TableStyleMedium2" showFirstColumn="0" showLastColumn="0" showRowStripes="1" showColumnStripes="0"/>' +
  '</table>';

/**
 * Sheet `S`: the table `Fruit` at `A1:B3` and a formula in `D1`. Sheet `Plain`: no table. Sheet
 * `Other`: a header row at `A1:B1` and no relationships part.
 */
export function fruitWorkbook(
  options: {
    readonly table?: string;
    readonly protect?: boolean;
    readonly merges?: readonly string[];
    /** The `x:tableParts` element of `S` (or what wraps it), in place of the plain one. */
    readonly tableParts?: string;
    /** The `x:extLst` children of `Other`. */
    readonly otherExt?: string;
  } = {}
): FixtureWorkbook {
  return {
    sheets: [
      {
        name: 'S',
        rows:
          row(1, [
            c('A1', 'Item'),
            c('B1', 'Qty'),
            c('C1', 'Note'),
            c('D1', 8, { f: 'SUM(B2:B3)' }),
          ]) +
          row(2, [c('A2', 'Apples'), c('B2', 3), c('C2', 'x')]) +
          row(3, [c('A3', 'Pears'), c('B3', 5)]),
        ...(options.protect ? { beforeMerges: '<sheetProtection sheet="1"/>' } : {}),
        ...(options.merges ? { merges: options.merges } : {}),
        afterPageSetup:
          options.tableParts ?? '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
        rels: [['rIdT1', TABLE_REL, '../tables/table1.xml']],
      },
      { name: 'Plain', rows: row(1, [c('A1', 1)]) },
      {
        name: 'Other',
        rows: row(1, [c('A1', 'H1'), c('B1', 'H2')]) + row(2, [c('A2', 1), c('B2', 2)]),
        ...(options.otherExt ? { ext: options.otherExt } : {}),
      },
    ],
    extraParts: [
      ['xl/tables/table1.xml', TABLE_CONTENT_TYPE, enc.encode(options.table ?? fruitXml())],
    ],
  };
}

export function open(wb: FixtureWorkbook): XlsxPackage {
  const read = readXlsx(buildXlsx(wb));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
}

export const sheetPart = (pkg: XlsxPackage, sheet: string) =>
  sheetByName(workbookIndex(pkg)!, sheet)!.partName!;

export const tablesOn = (pkg: XlsxPackage, sheet: string) =>
  sheetTables(pkg, sheetPart(pkg, sheet)).tables;

/** The shown text of an existing cell (shared, inline or a plain value); undefined for none. */
export function cellText(pkg: XlsxPackage, sheet: string, row0: number, col0: number) {
  const part = xmlPartOf(pkg, sheetPart(pkg, sheet))!;
  const el = sheetIndex(part).cells.get(cellKey(row0, col0))?.el;
  if (!el) return undefined;
  const t = attr(el, 't');
  const v = textOf(child(el, 'x:v'));
  // `x:t` is `ST_Xstring` (22.9.2.19): its `_xHHHH_` escapes are decoded.
  if (t === 's')
    return decodeXstring(plainText(sharedStringItems(pkg, workbookIndex(pkg)!)[Number(v)]!) ?? '');
  if (t === 'inlineStr') return decodeXstring(textOf(child(child(el, 'x:is'), 'x:t')));
  return child(el, 'x:v') ? v : undefined;
}

/** What the test checks saw, for the tests of which check an op calls. */
export interface CheckLog {
  readonly calls: string[];
  readonly guardSheets: (readonly string[])[];
  readonly changes: TableChange[];
}

/**
 * Test checks: exact, small versions of the production checks. `refuse` makes the named check
 * refuse with its usual code.
 */
export function testChecks(
  refuse: ReadonlySet<keyof TableChecks> = new Set(),
  log: CheckLog = { calls: [], guardSheets: [], changes: [] }
): TableChecks & { readonly log: CheckLog } {
  const no = (code: OpRejection['code'], subject: string): OpRejection => ({
    code,
    subject,
    detail: 'test check',
  });
  const nameOf = (pkg: XlsxPackage, part: string) =>
    workbookIndex(pkg)!.sheets.find((s) => s.partName === part)!.name;
  // The tables of the workbook (of `part` only, when given), without `except`.
  const others = (pkg: XlsxPackage, except?: ResolvedTable, part?: string): TableInfo[] => {
    const all: TableInfo[] = [];
    for (const s of workbookIndex(pkg)!.sheets)
      if (s.partName && s.kind === 'worksheet' && (part === undefined || s.partName === part))
        for (const t of sheetTables(pkg, s.partName).tables)
          if (t.partName !== except?.info.partName) all.push(t);
    return all;
  };
  return {
    log,
    resolveTable(pkg, sheet, selector) {
      log.calls.push('resolveTable');
      const entry = sheetByName(workbookIndex(pkg)!, sheet);
      const info = entry?.partName
        ? sheetTables(pkg, entry.partName).tables.find(
            (t) => t.displayName.toUpperCase() === selector.toUpperCase()
          )
        : undefined;
      if (!info || !entry?.partName) return no('table-unknown', selector);
      return { info, sheetName: entry.name, sheetPart: entry.partName };
    },
    tableNameRejection(pkg, name, except) {
      log.calls.push('tableNameRejection');
      if (refuse.has('tableNameRejection') || !/^[A-Za-z_\\][A-Za-z0-9_.]*$/.test(name))
        return no('table-name-invalid', name);
      if (others(pkg, except).some((t) => t.displayName.toUpperCase() === name.toUpperCase()))
        return no('table-name-taken', name);
      return undefined;
    },
    tableRangeRejection(pkg, part, range, except) {
      log.calls.push('tableRangeRejection');
      if (refuse.has('tableRangeRejection') || range[2] - range[0] < 1)
        return no('table-range-invalid', part);
      const meets = others(pkg, except, part).some(
        (t) =>
          t.range[0] <= range[2] &&
          range[0] <= t.range[2] &&
          t.range[1] <= range[3] &&
          range[1] <= t.range[3]
      );
      return meets ? no('table-overlap', part) : undefined;
    },
    emptyRowsRejection(_pkg, part) {
      log.calls.push('emptyRowsRejection');
      return refuse.has('emptyRowsRejection') ? no('table-range-invalid', part) : undefined;
    },
    headerNames(pkg, part, range) {
      log.calls.push('headerNames');
      if (refuse.has('headerNames')) return no('table-headers-invalid', part);
      const names: string[] = [];
      for (let col = range[1]; col <= range[3]; col++) {
        const text = cellText(pkg, nameOf(pkg, part), range[0], col);
        if (!text?.trim()) return no('table-headers-invalid', part);
        names.push(text);
      }
      return names;
    },
    headerEditRejection(_before, after, parts) {
      log.calls.push('headerEditRejection');
      log.guardSheets.push([...parts]);
      if (refuse.has('headerEditRejection')) return no('table-header', parts.join());
      for (const part of parts)
        for (const t of sheetTables(after, part).tables)
          for (const col of t.columns) {
            const text = cellText(after, nameOf(after, part), t.range[0], col.col);
            if (text !== col.name) return no('table-header', `${t.displayName}[${col.name}]`);
          }
      return undefined;
    },
    tableReferenceRejection(_pkg, table, change) {
      log.calls.push('tableReferenceRejection');
      log.changes.push(change);
      return refuse.has('tableReferenceRejection')
        ? no('table-reference', table.info.displayName)
        : undefined;
    },
  };
}
