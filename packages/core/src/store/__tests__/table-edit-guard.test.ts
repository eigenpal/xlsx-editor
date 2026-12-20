// The checks of every transaction that table editing adds (change `workbook-table-editing`, task
// 2.1): the refusal of an op name that no op has, and the table guard of `header-guard.ts`. The
// guard reads only the changed worksheet parts that have tables; a new merged range that meets a
// table is refused, and a header cell edit goes to `headerEditRejection`.
//
// ECMA-376 Part 1: `x:tableColumn/@name` (`CT_TableColumn`, 18.5.1.3) is the text of the header
// cell; `x:mergeCell` (`CT_MergeCell`, 18.3.1.54); `x:tableParts` (`CT_TableParts`, 18.3.1.95).

import { afterEach, beforeEach, describe, expect, test } from 'bun:test';
import { attr, child, children } from '../package/query.ts';
import { xmlPartOf, type XlsxPackage } from '../package/package.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { opNameRejection } from '../store/op-names.ts';
import type { HistoryOp, OpRejection, WorkbookOp } from '../store/ops.ts';
import { tableChecksTestHook } from '../table-edit/checks.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import { isTableOp } from '../table-edit/table-op-names.ts';
import type { TableChecks } from '../table-edit/table-op-types.ts';
import { workbookTables } from '../workbook/table-index.ts';
import { tableWorkTestRecorder } from '../workbook/table-work.ts';
import {
  TABLE_REL,
  cellText,
  fruitWorkbook,
  open,
  sheetPart,
  testChecks,
} from './table-edit-helpers.ts';

const work = tableEditWorkTestRecorder();
const indexWork = tableWorkTestRecorder();
let checks = testChecks();
const useChecks = (refuse: readonly (keyof TableChecks)[] = []) => {
  checks = testChecks(new Set(refuse));
  tableChecksTestHook(checks);
};
beforeEach(() => {
  useChecks();
  work.reset();
  indexWork.reset();
});
afterEach(() => tableChecksTestHook());

const storeOf = (options?: Parameters<typeof fruitWorkbook>[0]) => {
  const store = new WorkbookDocumentStore(open(fruitWorkbook(options)));
  workbookTables(store.package);
  work.reset();
  indexWork.reset();
  return store;
};
const set = (sheet: string, ref: string, value: string | number): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: typeof value === 'number' ? { type: 'number', value } : { type: 'string', value },
});
const merge = (sheet: string, ref: string): WorkbookOp => ({ op: 'mergeCells', sheet, ref });

function refused(store: WorkbookDocumentStore, code: OpRejection['code'], ...ops: WorkbookOp[]) {
  const before = store.package;
  const revision = store.revision;
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : r.rejection.code).toBe(code);
  expect(store.package).toBe(before);
  expect(store.revision).toBe(revision);
  return r.ok ? undefined : r.rejection;
}
function applied(store: WorkbookDocumentStore, ...ops: WorkbookOp[]) {
  const r = store.transact(ops);
  expect(r.ok ? 'ok' : JSON.stringify(r.rejection)).toBe('ok');
}
const mergesOf = (pkg: XlsxPackage, sheet: string) =>
  children(child(xmlPartOf(pkg, sheetPart(pkg, sheet))!.root, 'x:mergeCells'), 'x:mergeCell').map(
    (m) => attr(m, 'ref')
  );

describe('an op name that no op has', () => {
  test('is refused before any op applies, and never reaches the cell write', () => {
    const store = storeOf();
    const bogus = {
      op: 'setCellValues',
      sheet: 'Plain',
      ref: 'A1',
      value: { type: 'number', value: 9 },
    } as unknown as WorkbookOp;
    const r = refused(store, 'unsupported-op', bogus);
    expect(r?.detail).toBe('"setCellValues" is not an op');
    // A valid op before it does not apply either: the transaction is refused whole.
    refused(store, 'unsupported-op', set('Plain', 'B1', 2), bogus);
    expect(cellText(store.package, 'Plain', 0, 0)).toBe('1');
    expect(cellText(store.package, 'Plain', 0, 1)).toBeUndefined();
    expect(store.canUndo).toBe(false);
    // The same refusal in a dry run.
    const dry = store.dryRun([bogus]);
    expect(dry.ok ? 'ok' : dry.rejection.code).toBe('unsupported-op');
  });

  test('names that an object inherits, and names that are not text, are not ops', () => {
    for (const name of ['__proto__', 'constructor', 'toString', 'hasOwnProperty', '', 7, null]) {
      const op = { op: name } as unknown as WorkbookOp;
      expect(opNameRejection(op)?.code).toBe('unsupported-op');
      expect(isTableOp({ op: String(name) })).toBe(false);
    }
    const long = opNameRejection({ op: 'x'.repeat(500) });
    expect(long?.detail?.length).toBeLessThan(100);
  });

  test('an inverse op is refused in a transaction; each typed op passes', () => {
    const store = storeOf();
    for (const op of ['restoreRow', 'restoreStyles', 'restoreParts'] as const) {
      const r = refused(store, 'bad-value', {
        op,
        partName: '/x',
        part: null,
      } as unknown as WorkbookOp);
      expect(r?.detail).toContain('inverse op');
    }
    const typed: HistoryOp['op'][] = [
      'setCellValue',
      'mergeCells',
      'createTable',
      'resizeTable',
      'appendTableRows',
      'renameTable',
      'renameTableColumn',
      'convertTableToRange',
      'deleteTable',
    ];
    for (const op of typed) expect(opNameRejection({ op })).toBeUndefined();
  });
});

describe('the table guard', () => {
  test('an edit of a sheet without tables reads no table and no index', () => {
    const store = storeOf();
    applied(store, set('Plain', 'B2', 4), merge('Plain', 'C1:D1'));
    const w = work.snapshot();
    expect([w.guardSkips, w.guardSheets, w.guardTables]).toEqual([1, 0, 0]);
    expect(checks.log.calls).toEqual([]);
    expect(indexWork.snapshot().sheetBuilds).toBe(0);
  });

  test('an edit of records places the tables of that sheet and reads no header cell', () => {
    const store = storeOf();
    applied(store, set('S', 'A2', 'Plums'), set('S', 'C3', 1));
    const w = work.snapshot();
    // One sheet with one table: its place comes from the part object, and the header row is the
    // same element after the edit, so the header check is not called.
    expect([w.guardSkips, w.guardSheets, w.guardTables]).toEqual([0, 1, 1]);
    expect(checks.log.calls).toEqual([]);
    expect([indexWork.snapshot().sheetBuilds, indexWork.snapshot().definitionParses]).toEqual([
      0, 0,
    ]);
    // Two sheets in one transaction: one with tables, one without.
    work.reset();
    applied(store, set('S', 'C3', 2), set('Plain', 'A1', 2));
    expect([work.snapshot().guardSkips, work.snapshot().guardSheets]).toEqual([1, 1]);
  });

  test('a relationship id with whitespace still places the table of an edit of records', () => {
    // `@Id` is an `xsd:ID` (ECMA-376 Part 2, 6.5.3.4), so ` rIdT1 ` is the id that
    // `r:id="rIdT1"` names, and the guard places the table from its part object.
    const wb = fruitWorkbook();
    const store = new WorkbookDocumentStore(
      open({
        ...wb,
        sheets: wb.sheets.map((s) =>
          s.name === 'S' ? { ...s, rels: [[' rIdT1 ', TABLE_REL, '../tables/table1.xml']] } : s
        ),
      })
    );
    workbookTables(store.package);
    work.reset();
    applied(store, set('S', 'A2', 'Plums'));
    const w = work.snapshot();
    expect([w.guardSkips, w.guardSheets, w.guardTables]).toEqual([0, 1, 1]);
    expect(checks.log.calls).toEqual([]);
  });

  test('an edit of a header row goes to the header check of that sheet only', () => {
    const store = storeOf();
    refused(store, 'table-header', set('S', 'B1', 'Count'));
    refused(store, 'table-header', { op: 'clearValues', sheet: 'S', ref: 'A1:B1' });
    expect(checks.log.guardSheets).toEqual([
      [sheetPart(store.package, 'S')],
      [sheetPart(store.package, 'S')],
    ]);
    // The header cell keeps its text, so the edit passes. `C1` is in the header row, outside
    // the table: the row changed, so the check runs, and it finds each name in place.
    applied(store, set('S', 'B1', 'Qty'), set('S', 'C1', 'Notes'));
    useChecks(['headerEditRejection']);
    refused(store, 'table-header', set('S', 'C1', 'Other'));
    // An edit of records does not call the check.
    applied(store, set('S', 'C3', 1));
  });

  test('a new merged range that meets a table is refused', () => {
    const store = storeOf();
    const r = refused(store, 'table-overlap', merge('S', 'B3:C3'));
    expect(r?.subject).toBe('B3:C3 (Fruit)');
    refused(store, 'table-overlap', merge('S', 'A3:A4'));
    expect(work.snapshot().guardTables).toBe(2);
    // A merged range beside the table passes, and the merge is written.
    applied(store, merge('S', 'C2:C3'));
    expect(mergesOf(store.package, 'S')).toEqual(['C2:C3']);
  });

  test('a merged range that the file already had does not stop other edits', () => {
    const store = storeOf({ merges: ['A3:B3'] });
    applied(store, set('S', 'C2', 'y'), merge('S', 'D2:D3'));
    expect(mergesOf(store.package, 'S')).toEqual(['A3:B3', 'D2:D3']);
  });

  test('undo and redo do not run the guard', () => {
    const store = storeOf();
    applied(store, {
      op: 'renameTableColumn',
      sheet: 'S',
      table: 'Fruit',
      column: 5,
      name: 'Count',
    });
    useChecks(['headerEditRejection']);
    work.reset();
    expect(store.undo().ok).toBe(true);
    expect(store.redo().ok).toBe(true);
    expect([work.snapshot().guardSheets, work.snapshot().guardSkips]).toEqual([0, 0]);
  });
});

describe('the checks of this build', () => {
  test('an ordinary edit of a sheet with tables passes', () => {
    tableChecksTestHook();
    const store = storeOf();
    applied(store, set('S', 'A2', 'Plums'), set('S', 'C2', 'z'));
    expect(cellText(store.package, 'S', 1, 0)).toBe('Plums');
  });
});
