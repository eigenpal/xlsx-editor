// The typed table ops through `WorkbookDocumentStore.transact` (change `workbook-table-editing`,
// task 2.1): the parts, relationships and content types that each op writes, stable column ids,
// the refusals, undo and redo, save and reopen, and the work counts. The ops run with the test
// checks of `table-edit-helpers.ts`; `table-edit-guard.test.ts` covers the guard and the checks
// of this build.
//
// ECMA-376 Part 1: `x:table` (`CT_Table`, 18.5.1.2), `x:tableColumn` (`CT_TableColumn`,
// 18.5.1.3), `x:tablePart` (`CT_TablePart`, 18.3.1.94) in `x:tableParts` (`CT_TableParts`,
// 18.3.1.95), and the Table Definition Part (12.3.21).

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import {
  canonicalPackageFingerprint,
  contentTypeOf,
  partOf,
  readXlsx,
  relationshipsOf,
  xmlPartOf,
  type XlsxPackage,
} from '../package/package.ts';
import { attr, child, children } from '../package/query.ts';
import { saveXlsx } from '../package-write/save.ts';
import { serializeXmlPart } from '../package-write/serialize.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { OpRejection, WorkbookOp } from '../store/ops.ts';
import { tableChecksTestHook } from '../table-edit/checks.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import type { TableChecks } from '../table-edit/table-op-types.ts';
import { sheetTables as sheetTablesOf, workbookTables } from '../workbook/table-index.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';
import {
  TABLE_REL,
  cellText,
  fruitWorkbook,
  fruitXml,
  open,
  sheetPart,
  tablesOn,
  testChecks,
} from './table-edit-helpers.ts';

const sheetTables = (pkg: XlsxPackage, sheet: string) => sheetTablesOf(pkg, sheetPart(pkg, sheet));
const TABLE_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.table+xml';
const work = tableEditWorkTestRecorder();
const indexWork = tableWorkTestRecorder();

let checks = testChecks();
beforeEach(() => {
  checks = testChecks();
  tableChecksTestHook(checks);
  work.reset();
  indexWork.reset();
});
afterEach(() => tableChecksTestHook());

const useChecks = (refuse: readonly (keyof TableChecks)[]) => {
  checks = testChecks(new Set(refuse));
  tableChecksTestHook(checks);
};

const storeOf = (options?: Parameters<typeof fruitWorkbook>[0]) =>
  new WorkbookDocumentStore(open(fruitWorkbook(options)));

/** Apply `ops`, expect success and return the new package. */
function apply(store: WorkbookDocumentStore, ...ops: WorkbookOp[]): XlsxPackage {
  const r = store.transact(ops);
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return store.package;
}

/** Expect a refusal with `code` that changes nothing, and return its detail. */
function refused(store: WorkbookDocumentStore, code: OpRejection['code'], ...ops: WorkbookOp[]) {
  const before = store.package;
  const revision = store.revision;
  const undo = store.canUndo;
  const r = store.transact(ops);
  expect(r.ok).toBe(false);
  if (r.ok) return '';
  expect(r.rejection.code).toBe(code);
  expect(store.package).toBe(before);
  expect(store.revision).toBe(revision);
  expect(store.canUndo).toBe(undo);
  return r.rejection.detail ?? '';
}

const tableRoot = (pkg: XlsxPackage, part = '/xl/tables/table1.xml') => {
  const p = partOf(pkg, part);
  if (p?.kind === 'xml') return p.xml.root;
  const reread = readXlsx(saveXlsx(pkg));
  if (!reread.ok) throw new Error('reopen');
  return xmlPartOf(reread.pkg, part)!.root;
};
const columnsOf = (pkg: XlsxPackage, part?: string) =>
  children(child(tableRoot(pkg, part), 'x:tableColumns'), 'x:tableColumn').map((c) => [
    attr(c, 'id'),
    attr(c, 'name'),
  ]);
const sheetRoot = (pkg: XlsxPackage, sheet = 'S') => xmlPartOf(pkg, sheetPart(pkg, sheet))!.root;
const fullCalc = (pkg: XlsxPackage) =>
  attr(child(xmlPartOf(pkg, '/xl/workbook.xml')!.root, 'x:calcPr'), 'fullCalcOnLoad');

/** The text of each part; the workbook part without `@fullCalcOnLoad`, which undo keeps. */
function partTexts(pkg: XlsxPackage): Map<string, string> {
  const out = new Map<string, string>();
  for (const [name, part] of pkg.parts) {
    const text =
      part.kind === 'xml'
        ? String(serializeXmlPart(part.xml))
        : `${part.kind}:${part.bytes.join()}`;
    out.set(name, name === '/xl/workbook.xml' ? text.replace(' fullCalcOnLoad="1"', '') : text);
  }
  return out;
}

/**
 * Undo, then redo. Undo puts back each part as it was before the op, except the full calculation
 * flag of design D3 (`x:calcPr/@fullCalcOnLoad`), which undo never clears (`ops.ts`). Redo
 * gives the package of the op again.
 */
function roundTrip(store: WorkbookDocumentStore, before: XlsxPackage, after: XlsxPackage) {
  expect(store.undo().ok).toBe(true);
  expect(partTexts(store.package)).toEqual(partTexts(before));
  expect(fullCalc(store.package)).toBe('1');
  expect(store.redo().ok).toBe(true);
  expect(canonicalPackageFingerprint(store.package)).toBe(canonicalPackageFingerprint(after));
}

/** Save, reopen, and return the tables of `sheet` with the problems the index found. */
function reopened(pkg: XlsxPackage, sheet: string) {
  const read = readXlsx(saveXlsx(pkg));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return { pkg: read.pkg, tables: tablesOn(read.pkg, sheet) };
}

describe('createTable', () => {
  test('writes a table part, its relationship, content type and x:tablePart', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, {
      op: 'createTable',
      sheet: 'Other',
      ref: 'A1:B2',
      name: 'Sales',
      hasHeaders: true,
    });
    const part = '/xl/tables/table2.xml';
    expect(contentTypeOf(after, part)).toBe(TABLE_TYPE);
    const rel = relationshipsOf(after, sheetPart(after, 'Other')).find((r) => r.type === TABLE_REL);
    expect(rel?.target).toBe(part);
    const parts = child(sheetRoot(after, 'Other'), 'x:tableParts');
    expect(attr(parts, 'count')).toBe('1');
    expect(children(parts, 'x:tablePart').map((p) => attr(p, 'r:id'))).toEqual([rel!.id]);
    const root = tableRoot(after, part);
    // `@id` is one more than the largest id of the workbook (3, the table `Fruit`).
    expect([
      attr(root, 'id'),
      attr(root, 'name'),
      attr(root, 'displayName'),
      attr(root, 'ref'),
    ]).toEqual(['4', 'Sales', 'Sales', 'A1:B2']);
    expect(attr(child(root, 'x:autoFilter'), 'ref')).toBe('A1:B2');
    expect(columnsOf(after, part)).toEqual([
      ['1', 'H1'],
      ['2', 'H2'],
    ]);
    expect(fullCalc(after)).toBe('1');
    expect(checks.log.calls).toEqual(
      expect.arrayContaining(['tableNameRejection', 'tableRangeRejection', 'headerNames'])
    );
    roundTrip(store, before, after);
    const back = reopened(after, 'Other');
    expect(back.tables.map((t) => [t.displayName, t.id])).toEqual([['Sales', 4]]);
    expect(sheetTables(back.pkg, 'Other').problems).toEqual([]);
  });

  test('a second table of a sheet joins its x:tableParts', () => {
    const store = storeOf();
    const after = apply(store, {
      op: 'createTable',
      sheet: 'S',
      ref: 'C1:C2',
      name: 'Notes',
      hasHeaders: true,
    });
    expect(attr(child(sheetRoot(after), 'x:tableParts'), 'count')).toBe('2');
    expect(tablesOn(after, 'S').map((t) => t.displayName)).toEqual(['Fruit', 'Notes']);
    expect(sheetTables(after, 'S').problems).toEqual([]);
  });

  test('refuses each invalid request before it writes', () => {
    const store = storeOf();
    const base = { op: 'createTable', sheet: 'Other', ref: 'A1:B2', name: 'Sales' } as const;
    refused(store, 'table-range-invalid', {
      ...base,
      hasHeaders: false as unknown as true,
    });
    refused(store, 'bad-reference', { ...base, ref: 'A1:B2,C3', hasHeaders: true });
    refused(store, 'unknown-sheet', { ...base, sheet: 'Nope', hasHeaders: true });
    refused(store, 'table-name-taken', { ...base, name: 'fruit', hasHeaders: true });
    refused(store, 'table-name-invalid', { ...base, name: '1x', hasHeaders: true });
    refused(store, 'table-overlap', { ...base, sheet: 'S', ref: 'B1:C3', hasHeaders: true });
    refused(store, 'table-headers-invalid', { ...base, ref: 'A1:C2', hasHeaders: true });
    useChecks(['tableRangeRejection']);
    refused(store, 'table-range-invalid', { ...base, hasHeaders: true });
  });

  test('a protected sheet refuses every table op as a structure change', () => {
    const store = storeOf({ protect: true });
    refused(store, 'locked', {
      op: 'createTable',
      sheet: 'S',
      ref: 'C1:C2',
      name: 'Notes',
      hasHeaders: true,
    });
    refused(store, 'locked', { op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' });
    expect(work.snapshot().appliedOps + work.snapshot().refusedOps).toBe(0);
  });
});

describe('resizeTable and appendTableRows', () => {
  test('a wider range keeps each column id and gives a new column the next id', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, { op: 'resizeTable', sheet: 'S', table: 'fruit', ref: 'A1:C3' });
    expect(attr(tableRoot(after), 'ref')).toBe('A1:C3');
    expect(attr(child(tableRoot(after), 'x:autoFilter'), 'ref')).toBe('A1:C3');
    expect(columnsOf(after)).toEqual([
      ['1', 'Item'],
      ['5', 'Qty'],
      ['6', 'Note'],
    ]);
    expect(attr(child(tableRoot(after), 'x:tableColumns'), 'count')).toBe('3');
    roundTrip(store, before, after);
    expect(reopened(after, 'S').tables[0]!.columns.map((c) => c.id)).toEqual([1, 5, 6]);
  });

  test('a narrower range drops the right column after the reference check', () => {
    const store = storeOf();
    const after = apply(store, { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:A3' });
    expect(columnsOf(after)).toEqual([['1', 'Item']]);
    expect(checks.log.changes).toEqual([{ kind: 'columns', removed: [5], range: [0, 0, 2, 0] }]);
    useChecks(['tableReferenceRejection']);
    const other = storeOf();
    refused(other, 'table-reference', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:A3',
    });
  });

  test('refuses a resize that moves the header row or the left column, or that a check refuses', () => {
    const store = storeOf();
    const resize = (ref: string): WorkbookOp => ({
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref,
    });
    refused(store, 'table-range-invalid', resize('A2:B4'));
    refused(store, 'table-range-invalid', resize('B1:B3'));
    refused(store, 'bad-reference', resize('A1'.repeat(3)));
    refused(store, 'table-unknown', { op: 'resizeTable', sheet: 'S', table: 'Nope', ref: 'A1:B4' });
    useChecks(['headerNames']);
    refused(store, 'table-headers-invalid', resize('A1:C3'));
    // The same range changes nothing and writes nothing.
    const r = store.transact([resize('A1:B3')]);
    expect(r.ok).toBe(true);
    expect(store.canUndo).toBe(false);
  });

  test('refuses a table with a totals row, a sort state or a column with a formula', () => {
    const totals = storeOf({ table: fruitXml(' totalsRowCount="1"') });
    refused(totals, 'table-unverified', {
      op: 'appendTableRows',
      sheet: 'S',
      table: 'Fruit',
      count: 1,
    });
    refused(totals, 'table-unverified', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:B4',
    });
    // CT_Table puts x:sortState before x:tableColumns (ECMA-376 Part 1, 18.5.1.2).
    const sorted = storeOf({
      table: fruitXml().replace(
        '<tableColumns',
        '<sortState ref="A2:B3"><sortCondition ref="A2:A3"/></sortState><tableColumns'
      ),
    });
    refused(sorted, 'table-unverified', {
      op: 'appendTableRows',
      sheet: 'S',
      table: 'Fruit',
      count: 1,
    });
    const formula = storeOf({
      table: fruitXml(
        '',
        'A1:C3',
        '<tableColumn id="6" name="Note"><calculatedColumnFormula>Fruit[[#This Row],[Qty]]</calculatedColumnFormula></tableColumn>'
      ),
    });
    const detail = refused(formula, 'table-unverified', {
      op: 'resizeTable',
      sheet: 'S',
      table: 'Fruit',
      ref: 'A1:B3',
    });
    expect(detail).toContain('formula');
  });

  test('appendTableRows extends the range after the empty-rows check', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, { op: 'appendTableRows', sheet: 'S', table: 'Fruit', count: 2 });
    expect(attr(tableRoot(after), 'ref')).toBe('A1:B5');
    expect(checks.log.calls).toContain('emptyRowsRejection');
    roundTrip(store, before, after);
    for (const count of [0, -1, 1.5, Number.NaN, 2_000_000])
      refused(store, 'bad-value', { op: 'appendTableRows', sheet: 'S', table: 'Fruit', count });
    useChecks(['emptyRowsRejection']);
    refused(store, 'table-range-invalid', {
      op: 'appendTableRows',
      sheet: 'S',
      table: 'Fruit',
      count: 1,
    });
  });
});

describe('renameTable and renameTableColumn', () => {
  test('renameTable sets @name and @displayName, and counts one part parse', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, { op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' });
    const root = tableRoot(after);
    expect([attr(root, 'name'), attr(root, 'displayName')]).toEqual(['Produce', 'Produce']);
    expect(checks.log.changes).toEqual([{ kind: 'rename', to: 'Produce' }]);
    expect(work.snapshot().tablePartParses).toBe(1);
    expect(work.snapshot().appliedOps).toBe(1);
    roundTrip(store, before, after);
  });

  test('renameTable refuses an invalid, taken or referenced name', () => {
    const store = storeOf();
    const rename = (name: string): WorkbookOp => ({
      op: 'renameTable',
      sheet: 'S',
      table: 'Fruit',
      name,
    });
    refused(store, 'table-name-invalid', rename('A B'));
    useChecks(['tableReferenceRejection']);
    refused(store, 'table-reference', rename('Produce'));
    expect(work.snapshot().refusedOps).toBe(2);
    expect(work.snapshot().tablePartParses).toBe(0);
  });

  test('renameTableColumn sets the column name and its header cell together', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, {
      op: 'renameTableColumn',
      sheet: 'S',
      table: 'Fruit',
      column: 5,
      name: 'Count',
    });
    expect(columnsOf(after)).toEqual([
      ['1', 'Item'],
      ['5', 'Count'],
    ]);
    expect(cellText(after, 'S', 0, 1)).toBe('Count');
    expect(checks.log.guardSheets).toEqual([[sheetPart(after, 'S')]]);
    roundTrip(store, before, after);
    expect(cellText(store.package, 'S', 0, 1)).toBe('Count');
    store.undo();
    expect(cellText(store.package, 'S', 0, 1)).toBe('Qty');
  });

  test('renameTableColumn refuses an unknown id, a blank or a repeated name', () => {
    const store = storeOf();
    const rename = (column: number, name: string): WorkbookOp => ({
      op: 'renameTableColumn',
      sheet: 'S',
      table: 'Fruit',
      column,
      name,
    });
    refused(store, 'table-unknown', rename(2, 'Count'));
    refused(store, 'table-headers-invalid', rename(5, ' '));
    refused(store, 'table-headers-invalid', rename(5, 'ITEM'));
    refused(store, 'table-headers-invalid', rename(5, 'x'.repeat(256)));
  });
});

describe('convertTableToRange and deleteTable', () => {
  test('convertTableToRange removes the part, relationship, content type and x:tableParts', () => {
    const store = storeOf();
    const before = store.package;
    const after = apply(store, { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' });
    expect(partOf(after, '/xl/tables/table1.xml')).toBeUndefined();
    // No override names the part; the type of an `.xml` name is then the default of the package.
    expect(contentTypeOf(after, '/xl/tables/table1.xml')).not.toBe(TABLE_TYPE);
    expect(relationshipsOf(after, sheetPart(after, 'S')).some((r) => r.type === TABLE_REL)).toBe(
      false
    );
    expect(child(sheetRoot(after), 'x:tableParts')).toBeUndefined();
    expect([cellText(after, 'S', 0, 0), cellText(after, 'S', 1, 0)]).toEqual(['Item', 'Apples']);
    expect(checks.log.changes).toEqual([{ kind: 'remove' }]);
    roundTrip(store, before, after);
    expect(reopened(after, 'S').tables).toEqual([]);
  });

  test('deleteTable needs the confirmation, and then clears the values of the table only', () => {
    const store = storeOf();
    refused(store, 'table-destructive', {
      op: 'deleteTable',
      sheet: 'S',
      table: 'Fruit',
      confirm: undefined as unknown as 'delete-values',
    });
    const before = store.package;
    const after = apply(store, {
      op: 'deleteTable',
      sheet: 'S',
      table: 'Fruit',
      confirm: 'delete-values',
    });
    expect(partOf(after, '/xl/tables/table1.xml')).toBeUndefined();
    for (let r = 0; r < 3; r++)
      for (let col = 0; col < 2; col++) expect(cellText(after, 'S', r, col)).toBeUndefined();
    expect([cellText(after, 'S', 0, 2), cellText(after, 'S', 1, 2)]).toEqual(['Note', 'x']);
    roundTrip(store, before, after);
  });

  test('refuses to remove a table part that has relationships of its own', () => {
    const wb = fruitWorkbook();
    const store = new WorkbookDocumentStore(
      open({
        ...wb,
        extraParts: [
          ...wb.extraParts!,
          [
            'xl/tables/_rels/table1.xml.rels',
            'application/vnd.openxmlformats-package.relationships+xml',
            new TextEncoder().encode(
              '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>'
            ),
          ],
        ],
      })
    );
    refused(store, 'table-unverified', { op: 'convertTableToRange', sheet: 'S', table: 'Fruit' });
  });
});

describe('the work of one table op', () => {
  test('the op and the guard read no sheet index beyond the checks', () => {
    const store = storeOf();
    workbookTables(store.package);
    indexWork.reset();
    apply(store, { op: 'renameTable', sheet: 'S', table: 'Fruit', name: 'Produce' });
    const w = work.snapshot();
    expect([w.appliedOps, w.tablePartParses, w.guardSheets, w.guardSkips, w.guardTables]).toEqual([
      1, 1, 0, 0, 0,
    ]);
    // The test checks read the cached index of the package before the op. The op writes only the
    // table part, so the guard reads no worksheet and builds no index.
    expect(indexWork.snapshot().sheetBuilds).toBe(0);
  });
});
