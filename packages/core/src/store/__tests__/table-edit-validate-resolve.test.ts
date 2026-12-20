// The table that an edit names, and the name that an edit gives a table (change
// `workbook-table-editing`, task 2.1; ECMA-376 Part 1, 18.5.1.2 and 18.17.2.5).

import { describe, expect, test } from 'bun:test';
import { tablePreviewWorkbook } from '../../../../../scripts/fixtures/table-cases.ts';
import { resolveTable } from '../table-edit/resolve.ts';
import type { ResolvedTable } from '../table-edit/table-op-types.ts';
import { MAX_TABLE_NAME, tableNameRejection } from '../table-edit/validate-name.ts';
import type { OpRejection } from '../store/ops.ts';
import {
  bookWith,
  c,
  measure,
  open,
  row,
  tableXml,
  TABLE_REL,
} from './table-edit-validate-helpers.ts';

const resolved = (r: ResolvedTable | OpRejection): ResolvedTable => {
  if ('code' in r) throw new Error(r.detail);
  return r;
};
const rejection = (r: ResolvedTable | OpRejection | undefined): OpRejection => {
  if (!r || !('code' in r)) throw new Error('expected a rejection');
  return r;
};

const ROWS = row(1, [c('A1', 'A'), c('B1', 'B')]) + row(2, [c('A2', 1), c('B2', 2)]);

describe('resolveTable', () => {
  const pkg = open(tablePreviewWorkbook());

  test('the one table of the sheet whose display name equals the selector without case', () => {
    const t = resolved(resolveTable(pkg, 'Items', 'rates'));
    expect([t.info.displayName, t.sheetName, t.sheetPart]).toEqual([
      'Rates',
      'Items',
      '/xl/worksheets/sheet1.xml',
    ]);
  });

  test('an unknown sheet and a table of another sheet', () => {
    expect(rejection(resolveTable(pkg, 'Nope', 'Items')).code).toBe('unknown-sheet');
    const r = rejection(resolveTable(pkg, 'Log', 'Items'));
    expect([r.code, r.subject]).toEqual(['table-unknown', 'Items']);
  });

  test('tables that share a cell, a table with a problem, and a table of another type', () => {
    const overlap = open(
      bookWith(ROWS, [
        tableXml(1, 'Alpha', 'A1:B2', ['A', 'B']),
        tableXml(2, 'Beta', 'B1:C2', ['B', 'C']),
      ])
    );
    expect(rejection(resolveTable(overlap, 'S', 'alpha')).code).toBe('table-unverified');
    const dxf = open(
      bookWith(ROWS, [tableXml(1, 'Alpha', 'A1:B2', ['A', 'B'], '', ' headerRowDxfId="9"')])
    );
    const r = rejection(resolveTable(dxf, 'S', 'Alpha'));
    expect([r.code, r.detail]).toEqual([
      'table-unverified',
      '/xl/tables/table1.xml: dxf-out-of-range',
    ]);
    const query = open(
      bookWith(ROWS, [tableXml(1, 'Alpha', 'A1:B2', ['A', 'B'], '', ' tableType="queryTable"')])
    );
    expect(rejection(resolveTable(query, 'S', 'Alpha')).detail).toContain(
      'table type is queryTable'
    );
  });

  test('two tables with one display name refuse; an unread table part refuses an unknown name', () => {
    const twice = open(
      bookWith(ROWS, [tableXml(1, 'Alpha', 'A1:A2', ['A']), tableXml(2, 'Alpha', 'B1:B2', ['B'])])
    );
    expect(rejection(resolveTable(twice, 'S', 'Alpha')).code).toBe('table-unverified');
    const missing = open({
      ...bookWith(ROWS, []),
      sheets: [
        {
          name: 'S',
          rows: ROWS,
          afterPageSetup: '<tableParts count="1"><tablePart r:id="rIdT1"/></tableParts>',
          rels: [['rIdT1', TABLE_REL, '../tables/missing.xml']],
        },
      ],
    });
    const r = rejection(resolveTable(missing, 'S', 'Anything'));
    expect([r.code, r.detail]).toEqual([
      'table-unverified',
      'S: a table part is not read (missing-part rIdT1)',
    ]);
  });
});

describe('tableNameRejection', () => {
  const pkg = open(tablePreviewWorkbook());

  test('a new name compares once with each table name and each defined name', () => {
    const { result, work } = measure(() => tableNameRejection(pkg, 'Orders'));
    expect(result).toBeUndefined();
    // `@name` and `@displayName` of two tables, and one defined name.
    expect(work).toEqual({ namesCompared: 5 });
  });

  test('a name that a table or a defined name has, without case', () => {
    const r = tableNameRejection(pkg, 'ITEMS')!;
    expect([r.code, r.subject]).toEqual(['table-name-taken', 'table Items']);
    const named = open({
      ...tablePreviewWorkbook(),
      definedNames: '<definedName name="Total">Items!$A$1</definedName>',
    });
    const d = tableNameRejection(named, 'total')!;
    expect([d.code, d.subject]).toEqual(['table-name-taken', 'defined name Total']);
  });

  test('a rename of a table to its own name in another case', () => {
    const items = resolveTable(pkg, 'Items', 'Items') as ResolvedTable;
    expect(tableNameRejection(pkg, 'ITEMS', items)).toBeUndefined();
    expect(tableNameRejection(pkg, 'rates', items)?.code).toBe('table-name-taken');
  });

  test('the grammar, the cell reference forms of 18.17.5.1, and the length', () => {
    for (const bad of ['', 'A1', 'xfd1048576', 'R1C1', 'r', 'TRUE', 'has space', '1st', 'a-b'])
      expect(tableNameRejection(pkg, bad)?.code).toBe('table-name-invalid');
    for (const good of ['XFE1', 'LOGO1000', '_x', '\\a', 'Q1.Sales'])
      expect(tableNameRejection(pkg, good)).toBeUndefined();
    expect(tableNameRejection(pkg, 'a'.repeat(MAX_TABLE_NAME))).toBeUndefined();
    expect(tableNameRejection(pkg, 'a'.repeat(MAX_TABLE_NAME + 1))?.code).toBe(
      'table-name-invalid'
    );
  });
});
