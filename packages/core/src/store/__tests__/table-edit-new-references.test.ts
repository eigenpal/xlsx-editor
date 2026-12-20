// A reference that names nothing now and would name a table after the edit (change
// `workbook-table-editing`, task 2.1). A structured reference names a table by `@displayName`
// (`CT_Table`, ECMA-376 Part 1, 18.5.1.2) and a column by `@name` (`CT_TableColumn`, 18.5.1.3).
// The formula grammar of 18.17 states no rule for a reference without a table name; the check
// takes it to name the table that holds its cell (`Where`, `table-edit/references.ts`). So
// `createTable` would give a meaning to `Notes[Note]` anywhere and to `[@Note]` in the new range,
// and a resize that adds a column would give one to `Fruit[Note]`. A rename already refuses a
// reference to its new name; these edits refuse the same way. Each workbook is a small synthetic
// fixture.

import { describe, expect, test } from 'bun:test';
import { c } from '../../../../../scripts/fixtures/builder.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { fruitWorkbook, open, tablesOn } from './table-edit-helpers.ts';

const create: WorkbookOp = {
  op: 'createTable',
  sheet: 'S',
  name: 'Notes',
  ref: 'C1:C3',
  hasHeaders: true,
};
const grow: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:C3' };
const rename: WorkbookOp = {
  op: 'renameTableColumn',
  sheet: 'S',
  table: 'Fruit',
  column: 1,
  name: 'Note',
};

/** The fruit workbook with a formula `formula` in `at` of sheet `S` (or `Other`), and the edit. */
function edit(op: WorkbookOp, at: string, formula: string, sheet = 'S') {
  const wb = fruitWorkbook();
  const sheets = wb.sheets.map((s) => {
    if (s.name !== sheet) return s;
    const cell = c(at, 0, { f: formula });
    // Each cell that a test names exists in the fixture.
    if (!s.rows.includes(`<c r="${at}"`)) throw new Error(`no cell ${at}`);
    return { ...s, rows: s.rows.replace(new RegExp(`<c r="${at}".*?</c>`), cell) };
  });
  const pkg = open({ ...wb, sheets });
  const store = new WorkbookDocumentStore(pkg);
  const r = store.transact([op]);
  if (!r.ok) expect(store.package).toBe(pkg);
  return { r, store };
}

const named = (subject: string) => ({
  ok: false,
  rejection: { code: 'table-reference', subject },
});

describe('createTable', () => {
  test('a reference to the new table name refuses, wherever it is', () => {
    expect(edit(create, 'D1', 'SUM(Notes[Note])').r).toMatchObject(named('S!D1'));
    expect(edit(create, 'D1', 'ROWS(Notes)').r).toMatchObject(named('S!D1'));
    expect(edit(create, 'D1', 'COUNTA(notes[#All])').r).toMatchObject(named('S!D1'));
    expect(edit(create, 'B2', 'SUM(Notes[Note])', 'Other').r).toMatchObject(named('Other!B2'));
  });

  test('a reference without a table name refuses in the new range only', () => {
    expect(edit(create, 'C2', '[@Note]').r).toMatchObject(named('S!C2'));
    expect(edit(create, 'C2', 'LEN([@Other])').r).toMatchObject(named('S!C2'));
    // Inside Fruit it names Fruit, before and after.
    expect(edit(create, 'B2', 'SUM(Fruit[[#This Row],[Qty]])').r).toMatchObject({ ok: true });
  });

  test('a reference to another table, and a plain formula, do not stop it', () => {
    const { r, store } = edit(create, 'D1', 'SUM(Fruit[Qty])');
    expect(r).toMatchObject({ ok: true });
    expect(tablesOn(store.package, 'S').map((t) => t.displayName)).toEqual(['Fruit', 'Notes']);
    expect(edit(create, 'D1', 'SUM(C2:C3)').r).toMatchObject({ ok: true });
  });
});

describe('a resize that adds a column', () => {
  test('a reference to the added column name refuses', () => {
    expect(edit(grow, 'D1', 'SUM(Fruit[Note])').r).toMatchObject(named('S!D1'));
    expect(edit(grow, 'D1', 'SUM(Fruit[[Qty]:[Note]])').r).toMatchObject(named('S!D1'));
    expect(edit(grow, 'B2', 'SUM(Fruit[note])', 'Other').r).toMatchObject(named('Other!B2'));
  });

  test('a reference to a kept column follows it', () => {
    expect(edit(grow, 'D1', 'SUM(Fruit[Qty])').r).toMatchObject({ ok: true });
    expect(edit(grow, 'D1', 'SUM(Fruit[[Item]:[Qty]])').r).toMatchObject({ ok: true });
  });

  test('a resize that adds no column is not stopped by the name', () => {
    const append: WorkbookOp = { op: 'resizeTable', sheet: 'S', table: 'Fruit', ref: 'A1:B4' };
    expect(edit(append, 'D1', 'SUM(Fruit[Note])').r).toMatchObject({ ok: true });
  });
});

test('a column rename refuses a reference to its new name, as before', () => {
  expect(edit(rename, 'D1', 'SUM(Fruit[Note])').r).toMatchObject(named('S!D1'));
});
