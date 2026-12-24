/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
// Table edits of one store: the graph must bind each structured reference to the new definition.
// ECMA-376 Part 1: x:table (CT_Table, 18.5.1.2), x:tableColumn (CT_TableColumn, 18.5.1.3),
// x:autoFilter (CT_AutoFilter, 18.3.1.2) and SUBTOTAL (18.17.7.305). The writer does not take a
// table edit from a client yet, so these tests commit through the store.
import { expect, test } from 'bun:test';
import { parseCellRef, type CellInput, type WorkbookOp } from '@xlsx-editor.dev/core/store';
import { capture, open } from '../../workbook-source/__tests__/fixtures';
import { GraphBudget } from '../budget';
import { ConnectedCalculation } from '../connected';
import type { Released } from '../committed-ops';
import { writerProfiles } from '../writer-functions';
import { book, COLUMNS, tableXml } from './table-inputs';
import { c, row } from './writer-functions';

const FUNCTIONS = writerProfiles()['1900'];

function finish<T>(job: Generator<void, T>) {
  let item = job.next();
  while (!item.done) item = job.next();
  return item.value;
}

/** Calculate each revision with the graph of the last one, and also with a new graph. */
function calculation(bytes: Uint8Array, refs: readonly string[]) {
  const { store } = open(bytes);
  const events: Released[] = [];
  store.subscribe((change) =>
    events.push({
      fromRevision: change.fromRevision + 1,
      toRevision: change.toRevision + 1,
      change,
    })
  );
  function results(engine: ConnectedCalculation, changes: Released[]) {
    const view = {
      revision: store.revision + 1,
      storeRevision: store.revision,
      snapshot: capture(store),
    };
    const frame = finish(engine.synchronize(view, changes, new GraphBudget()));
    const run = finish(engine.prepare(frame, {}, new GraphBudget()));
    expect(finish(engine.commit(run, new GraphBudget(), () => true))).toBe(true);
    return refs.map((ref) => {
      const value = engine.outcome({ sheet: 'Result', ...parseCellRef(ref)! });
      return value?.kind === 'number' ? value.value : value?.kind;
    });
  }
  const warm = new ConnectedCalculation(FUNCTIONS);
  const check = (done: { readonly ok: boolean } | undefined) => {
    if (!done?.ok) throw Error(JSON.stringify(done));
  };
  return {
    read() {
      const values = results(warm, events.splice(0));
      expect(results(new ConnectedCalculation(FUNCTIONS), [])).toEqual(values);
      return values;
    },
    apply: (...ops: WorkbookOp[]) => check(store.transact(ops)),
    set: (ref: string, value: CellInput) =>
      check(store.transact([{ op: 'setCellValue', sheet: 'Inputs', ref, value }])),
    undo: () => check(store.undo()),
    redo: () => check(store.redo()),
  };
}

test('a filter set, changed, undone and cleared updates each subtotal', () => {
  const t = calculation(
    book(
      {
        A1: 'SUBTOTAL(9,Orders[Amount])',
        B1: 'SUBTOTAL(109,Orders[Amount])',
        C1: 'SUM(Orders[Amount])',
        D1: 'SUBTOTAL(103,Orders[Region])',
        E1: 'SUMIFS(Orders[Amount],Orders[Region],"South")',
      },
      { tables: [tableXml({ filter: '<autoFilter ref="A2:D6"/>' })] }
    ),
    ['A1', 'B1', 'C1', 'D1', 'E1']
  );
  const filter = (...values: string[]) =>
    t.apply({
      op: 'setTableFilter',
      sheet: 'Inputs',
      table: 'Orders',
      column: 1,
      values,
      blank: false,
    });
  const all = [140, 140, 140, 4, 21];
  expect(t.read()).toEqual(all);
  filter('North');
  expect(t.read()).toEqual([54, 54, 140, 2, 21]);
  // The table part is now a tree of the session. A value edit then patches the graph.
  t.set('B3', { type: 'number', value: 3 });
  expect(t.read()).toEqual([59, 59, 145, 2, 21]);
  filter('South', 'East');
  const last = [86, 86, 145, 2, 21];
  expect(t.read()).toEqual(last);
  for (let i = 0; i < 3; i++) t.undo();
  expect(t.read()).toEqual(all);
  for (let i = 0; i < 3; i++) t.redo();
  expect(t.read()).toEqual(last);
  t.apply({ op: 'clearTableFilter', sheet: 'Inputs', table: 'Orders' });
  expect(t.read()).toEqual([145, 145, 145, 4, 21]);
});

const plain = () => tableXml({ ref: 'A2:C6', attributes: '', columns: COLUMNS.slice(0, 3) });
const rows =
  row(2, [c('A2', 'Region'), c('B2', 'Qty'), c('C2', 'Price')]) +
  [3, 4, 5, 6].map((r) => row(r, [c('A' + r, 'North'), c('B' + r, r), c('C' + r, 1)])).join('');

test('a new table range binds each reader again', () => {
  const t = calculation(
    book({ A1: 'SUM(Orders[Qty])', B1: 'ROWS(Orders[Qty])' }, { rows, tables: [plain()] }),
    ['A1', 'B1']
  );
  expect(t.read()).toEqual([18, 4]);
  t.apply({ op: 'appendTableRows', sheet: 'Inputs', table: 'Orders', count: 2 });
  expect(t.read()).toEqual([18, 6]);
  t.set('B8', { type: 'number', value: 100 });
  expect(t.read()).toEqual([118, 6]);
  t.apply({ op: 'resizeTable', sheet: 'Inputs', table: 'Orders', ref: 'A2:C5' });
  expect(t.read()).toEqual([12, 3]);
  t.set('B8', { type: 'number', value: 7 });
  expect(t.read()).toEqual([12, 3]);
  t.undo();
  t.undo();
  expect(t.read()).toEqual([118, 6]);
  t.undo();
  t.undo();
  expect(t.read()).toEqual([18, 4]);
});

test('a new table gives its area to a later formula, and a named table keeps its name', () => {
  const t = calculation(book({ A1: 'SUM(Inputs!B3:B6)' }, { rows, tables: [], tableParts: '' }), [
    'A1',
  ]);
  const formula = (text: string) =>
    t.apply({ op: 'setCellValue', sheet: 'Result', ref: 'A1', value: { type: 'formula', text } });
  const rename = () =>
    t.apply({ op: 'renameTable', sheet: 'Inputs', table: 'Orders', name: 'Sales' });
  expect(t.read()).toEqual([18]);
  t.apply({ op: 'createTable', sheet: 'Inputs', ref: 'A2:C6', name: 'Orders', hasHeaders: true });
  formula('SUM(Orders[Price])');
  expect(t.read()).toEqual([4]);
  t.set('C3', { type: 'number', value: 5 });
  expect(t.read()).toEqual([8]);
  // The store refuses a rename while a formula names the table, so no reader keeps an old area.
  expect(rename).toThrow('table-reference');
  expect(t.read()).toEqual([8]);
  formula('1');
  rename();
  expect(() => formula('SUM(Orders[Price])')).toThrow('unknown-table');
  formula('SUM(Sales[Price])');
  expect(t.read()).toEqual([8]);
  // Back to the revision before the table, then forward again.
  for (let i = 0; i < 6; i++) t.undo();
  expect(t.read()).toEqual([18]);
  for (let i = 0; i < 6; i++) t.redo();
  expect(t.read()).toEqual([8]);
});
