// `sortWorksheetFilter` (change `workbook-table-editing`, task 2.2): the records of a list with a
// worksheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2) move as whole rows
// (`x:row`, `CT_Row`, 18.3.1.73), and nothing else moves. The expected orders are literal values
// of the made-up payments in `worksheet-filter-helpers.ts`. `worksheet-sort-refusals.test.ts`
// holds the refusals.

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { xmlPartOf } from '../package/package.ts';
import { attr, child, children } from '../package/query.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorksheetFilterOp, WorksheetSortKey } from '../table-edit/worksheet-filter-ops.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import {
  AMOUNT,
  BANK,
  INVOICE,
  PAYMENT,
  clear,
  done,
  filterXml,
  hidden,
  open,
  refusal,
  reload,
  savedXml,
  set,
  show,
  write,
} from './worksheet-filter-helpers.ts';

const PAID_ON = 0;
const sort = (...keys: WorksheetSortKey[]): WorksheetFilterOp => ({
  op: 'sortWorksheetFilter',
  sheet: 'Bank',
  keys,
});
const byAmount = sort({ colId: AMOUNT });
const INVOICES = '/xl/worksheets/sheet2.xml';

/** The saved rows from `first` to `last`, each as its number and its XML. */
function rows(store: WorkbookDocumentStore, first = 2, last = 5): (readonly [number, string])[] {
  return [...savedXml(store).matchAll(/<row r="(\d+)".*?(?:<\/row>|\/>(?=<row|<\/sheetData))/gs)]
    .map((m) => [Number(m[1]), m[0]] as const)
    .filter(([r]) => r >= first && r <= last);
}
/** The payment of each record in sheet order, such as `311`. */
const order = (store: WorkbookDocumentStore) =>
  rows(store).map(([, xml]) => /PAY-(\d+)/.exec(xml)?.[1]);
/** Each record without its position: every cell, format and row setting, by payment. */
const records = (store: WorkbookDocumentStore) =>
  new Map(
    rows(store).map(([r, xml]) => [
      /PAY-(\d+)/.exec(xml)?.[1],
      xml.replaceAll(new RegExp(`r="([A-Z]*)${r}"`, 'g'), 'r="$1"'),
    ])
  );
const partsOf = (store: WorkbookDocumentStore) => new Map(store.package.parts);

describe('the order of the payments', () => {
  const orders: readonly (readonly [string, WorksheetSortKey[], string[]])[] = [
    ['amount, ascending', [{ colId: AMOUNT }], ['311', '313', '312', '310']],
    ['amount, descending', [{ colId: AMOUNT, descending: true }], ['310', '312', '313', '311']],
    ['invoice, descending', [{ colId: INVOICE, descending: true }], ['313', '312', '311', '310']],
    [
      'equal dates, then amount',
      [{ colId: PAID_ON }, { colId: AMOUNT, descending: true }],
      ['310', '312', '313', '311'],
    ],
  ];
  for (const [name, keys, expected] of orders)
    test(name, () => {
      const store = open();
      const [before, parts, filter] = [records(store), partsOf(store), filterXml(store)];
      const [header] = rows(store, 1, 1);
      done(store, sort(...keys));
      expect(order(store)).toEqual(expected);
      // The date, the payment, the invoice, the amount and their formats stay one record.
      expect(records(store)).toEqual(before);
      expect(rows(store).map(([r]) => r)).toEqual([2, 3, 4, 5]);
      expect(rows(store, 1, 1)).toEqual([header!]);
      expect(filterXml(store)).toBe(filter);
      expect(savedXml(store)).not.toContain('sortState');
      // Only the list and the calculation request of the workbook change.
      const changed = [...store.package.parts].filter(([k, p]) => parts.get(k) !== p);
      expect(changed.map(([k]) => k).sort()).toEqual(['/xl/workbook.xml', BANK]);
      expect(savedXml(store, '/xl/workbook.xml')).toContain('Bank!$A$1:$D$5</definedName>');
      expect(savedXml(store, '/xl/workbook.xml')).toContain('fullCalcOnLoad="1"');
      expect(order(reload(store))).toEqual(expected);
    });

  test('keys that change no order make no edit and no undo step', () => {
    for (const op of [sort({ colId: PAID_ON }), sort({ colId: PAID_ON, descending: true })]) {
      const store = open();
      const before = store.package;
      expect(store.transact([op]).ok).toBe(true);
      expect(store.package).toBe(before);
      expect(store.canUndo).toBe(false);
    }
  });

  test('a sort by payment gives the order of the file again', () => {
    const store = open();
    const before = savedXml(store);
    done(store, byAmount, sort({ colId: PAYMENT }));
    expect(savedXml(store)).toBe(before);
  });

  test('case matters only when the op asks for it', () => {
    const cells = { C2: c('C2', 'b'), C3: c('C3', 'a'), C4: c('C4', 'B'), C5: c('C5', 'A') };
    const op = sort({ colId: INVOICE });
    expect(order(done(open({ cells }), op))).toEqual(['311', '313', '310', '312']);
    expect(order(done(open({ cells }), { ...op, caseSensitive: true } as typeof op))).toEqual([
      '313',
      '312',
      '311',
      '310',
    ]);
  });
});

describe('all records of the range, and only those', () => {
  test('rows outside the range stay, also a payment below it', () => {
    const store = open({
      after: row(6, [c('B6', 'PAY-314'), c('D6', 1)], 'hidden="1"') + row(9, [c('D9', 7)]),
    });
    const below = rows(store, 6, 9);
    done(store, byAmount);
    expect(order(store)).toEqual(['311', '313', '312', '310']);
    expect(below).toHaveLength(2);
    expect(rows(store, 6, 9)).toEqual(below);
  });

  test('a range that starts below row 1 leaves the rows above it', () => {
    const store = open({ ref: 'A3:D5' });
    const above = rows(store, 1, 3);
    done(store, byAmount);
    expect(rows(store, 1, 3)).toEqual(above);
    expect(order(store)).toEqual(['310', '311', '313', '312']);
  });

  test('a blank key is last in each direction, and a missing row is a blank record', () => {
    for (const [descending, expected] of [
      [false, ['311', '313', '310', '312']],
      [true, ['310', '313', '311', '312']],
    ] as const) {
      const store = done(
        open({ ref: 'A1:D8', filterName: '$A$1:$D$8', cells: { D4: '' } }),
        sort({ colId: AMOUNT, descending })
      );
      expect(rows(store, 2, 8).map(([r, x]) => [r, /PAY-(\d+)/.exec(x)![1]])).toEqual(
        expected.map((p, i) => [i + 2, p])
      );
    }
  });

  test('a range that names the whole grid does the work of its four stored rows', () => {
    const recorder = tableEditWorkTestRecorder();
    const work = (last: number) => {
      const store = open({ ref: `A1:D${last}`, filterName: `$A$1:$D$${last}` });
      recorder.reset();
      done(store, byAmount);
      const counts = { ...recorder.snapshot() };
      expect(order(store)).toEqual(['311', '313', '312', '310']);
      return counts;
    };
    // Ascending by amount, the payment 312 is the only record that keeps its row.
    const small = work(5);
    expect(small).toMatchObject({ sortRecords: 4, sortKeyCells: 4, sortRowsMoved: 3 });
    expect(work(1048576)).toEqual(small);
  });
});

describe('hidden payments', () => {
  const HIDE = { rows: { 2: 'hidden="1" ht="22" customHeight="1"' } };
  const moveHidden = { ...byAmount, confirm: 'move-hidden-rows' } as WorksheetFilterOp;
  const read = (store: WorkbookDocumentStore, page = {}) => {
    const r = store.worksheetRowVisibility({ sheet: 'Bank', ...page });
    if (!r.ok) throw new Error(JSON.stringify(r.rejection));
    return r.value;
  };

  test('a payment hidden in the file moves only after a confirmation', () => {
    const store = open(HIDE);
    const before = records(store);
    const r = refusal(store, byAmount);
    expect([r.code, r.subject, r.about]).toEqual([
      'table-destructive',
      'Bank!A1:D5',
      { kind: 'filter', name: 'Bank', range: 'A1:D5' },
    ]);
    done(store, moveHidden);
    // It moves with its flag and its height, and stays hidden.
    expect(hidden(store)).toEqual([5]);
    expect(records(store)).toEqual(before);
    // The file does not say why it is hidden, so a clear keeps it and the confirmed op shows it.
    done(store, clear());
    expect(hidden(store)).toEqual([5]);
    done(store, show);
    expect(hidden(store)).toEqual([]);
    for (let i = 0; i < 2; i += 1) store.undo();
    expect(records(store)).toEqual(before);
    expect(hidden(store)).toEqual([2]);
  });

  test('the question comes only for an order that changes, and after every other reason', () => {
    const same = open(HIDE);
    expect(same.transact([sort({ colId: PAID_ON })]).ok).toBe(true);
    expect(same.canUndo).toBe(false);
    // The confirmation answers only the question.
    const partial = open({ ...HIDE, other: 'Bank!D5' });
    for (const op of [byAmount, moveHidden])
      expect(refusal(partial, op).code).toBe('table-reference');
    const filtered = done(open(HIDE), set(INVOICE, ['INV-1005']));
    for (const op of [byAmount, moveHidden])
      expect(refusal(filtered, op).code).toBe('table-unverified');
    // With no hidden payment, the confirmation changes nothing.
    expect(savedXml(done(open(), moveHidden))).toBe(savedXml(done(open(), byAmount)));
  });

  test('a hidden row outside the records asks nothing', () => {
    const store = open({ after: row(7, [c('D7', 1)], 'hidden="1"') });
    done(store, byAmount);
    expect(hidden(store)).toEqual([7]);
  });

  test('after a reopen, the reader names the hidden payments before the sort moves them', () => {
    const store = reload(done(open(), set(INVOICE, ['INV-1001', 'INV-1005'])));
    const facts = {
      range: 'A1:D5',
      records: 4,
      evaluates: true,
      sortState: false,
      total: 2,
      offset: 0,
    };
    const rowsOf = (list: number[], reason: 'filter' | 'stored', failing: number[] = []) =>
      list.map((r) => ({ row: r - 1, reason, failing, undecided: [] }));
    const stored = rowsOf([3, 4], 'stored', [INVOICE]);
    expect(read(store)).toEqual({ ...facts, criteria: true, rows: stored });
    done(store, clear());
    expect(read(store)).toEqual({ ...facts, criteria: false, rows: rowsOf([3, 4], 'stored') });
    expect(store.dryRun([byAmount]).ok).toBe(false);
    done(store, moveHidden);
    expect(order(store)).toEqual(['311', '313', '312', '310']);
    expect(hidden(store)).toEqual([2, 4]);
    expect(read(store).rows).toEqual(rowsOf([2, 4], 'stored'));
  });

  test('a filter of the session clears before the sort, and works on the new order', () => {
    const store = done(open(), set(INVOICE, ['INV-1005']));
    expect(read(store).rows.map((r) => r.reason)).toEqual(['filter', 'filter', 'filter']);
    done(store, clear(), byAmount);
    expect(hidden(store)).toEqual([]);
    expect(read(store)).toMatchObject({ criteria: false, total: 0, rows: [] });
    done(store, set(INVOICE, ['INV-1001', 'INV-1005']));
    expect(hidden(store)).toEqual([2, 4]);
    done(store, clear());
    expect(hidden(store)).toEqual([]);
  });

  test('the reader gives pages, a stored sort state, and the reason of a refusal', () => {
    const store = open({
      filter: '<sortState ref="A2:D5"/>',
      protection: '<sheetProtection sheet="1"/>',
      rows: { 2: 'hidden="1"', 3: 'hidden="1"', 5: 'hidden="1"' },
    });
    const before = store.package;
    expect(read(store, { offset: 1, limit: 1 })).toEqual({
      range: 'A1:D5',
      records: 4,
      criteria: false,
      evaluates: true,
      sortState: true,
      total: 3,
      offset: 1,
      rows: [{ row: 2, reason: 'stored', failing: [], undecided: [] }],
    });
    expect(store.package).toBe(before);
    const code = (s: WorkbookDocumentStore, request: { sheet: string; limit?: number }) => {
      const r = s.worksheetRowVisibility(request);
      return r.ok ? 'ok' : r.rejection.code;
    };
    expect(code(store, { sheet: 'Bank', limit: 1001 })).toBe('bad-value');
    expect(code(store, { sheet: 'Lost' })).toBe('unknown-sheet');
    expect(code(store, { sheet: 'Invoices' })).toBe('table-unknown');
    expect(code(open({ ref: 'A1:D1' }), { sheet: 'Bank' })).toBe('table-unverified');
    // A range of the whole grid reads the stored rows only.
    expect(read(open({ ref: 'A1:D1048576', rows: { 4: 'hidden="1"' } }))).toMatchObject({
      records: 1048575,
      total: 1,
    });
  });
});

describe('history, save and reopen', () => {
  test('a sort and a filter undo and redo to the same worksheet parts', () => {
    const store = open();
    const states = [store.package.parts.get(BANK)!];
    for (const op of [byAmount, set(INVOICE, ['INV-1001', 'INV-1005'])]) {
      done(store, op);
      states.push(store.package.parts.get(BANK)!);
    }
    for (const part of [states[1], states[0]]) {
      expect(store.undo().ok).toBe(true);
      expect(store.package.parts.get(BANK)).toBe(part!);
    }
    expect(order(store)).toEqual(['310', '311', '312', '313']);
    for (const part of [states[1], states[2]]) {
      expect(store.redo().ok).toBe(true);
      expect(store.package.parts.get(BANK)).toBe(part!);
    }
    const reopened = reload(store);
    expect(order(reopened)).toEqual(['311', '313', '312', '310']);
    expect(hidden(reopened)).toEqual([2, 4]);
    expect(savedXml(reopened)).toBe(savedXml(store));
  });

  test('a transaction with a refused op sorts nothing, and an edit before a sort counts', () => {
    const store = open();
    const before = store.package;
    expect(store.transact([byAmount, set(AMOUNT, ['810'])]).ok).toBe(false);
    expect(store.package).toBe(before);
    expect(store.dryRun([byAmount]).ok).toBe(true);
    expect(store.package).toBe(before);
    expect(store.transact([write('C2', 'INV-1009'), sort({ colId: INVOICE })]).ok).toBe(true);
    expect(order(store)).toEqual(['311', '312', '313', '310']);
    expect(store.undo().ok).toBe(true);
    expect(order(store)).toEqual(['310', '311', '312', '313']);
  });
});

describe('formulas', () => {
  test('a formula of a payment follows its own row', () => {
    const own = (r: number) => c(`A${r}`, 1, { f: `ROUND(D${r}*0.2,2)` });
    const cells = { A2: own(2), A3: own(3), A4: own(4), A5: own(5) };
    const store = done(open({ cells }), byAmount);
    const formulas = rows(store).map(([, xml]) => /<f>(.*?)<\/f>/.exec(xml)![1]);
    expect(formulas).toEqual([2, 3, 4, 5].map((r) => `ROUND(D${r}*0.2,2)`));
  });

  test('a total over every payment stays as written, with the other formulas of the workbook', () => {
    for (const other of ['SUM(Bank!D2:D5)', 'SUM(Bank!$D:$D)', 'SUBTOTAL(109,Bank!D1:D9)']) {
      const store = open({ other, after: row(6, [c('D6', 3684.94, { f: 'SUM(D2:D5)' })]) });
      const sheet = store.package.parts.get(INVOICES);
      done(store, byAmount);
      expect(store.package.parts.get(INVOICES)).toBe(sheet!);
      expect(rows(store, 6, 6)[0]![1]).toContain('<f>SUM(D2:D5)</f>');
    }
  });
});

test('a table on other rows keeps its rows and its filter', () => {
  const store = open({
    after: row(8, [c('A8', 'Tag')]) + row(9, [c('A9', 'x')]) + row(10, [c('A10', 'y')]),
    tables: [['A8:A10', '']],
  });
  done(store, {
    op: 'setTableFilter',
    sheet: 'Bank',
    table: 'Side0',
    column: 1,
    values: ['x'],
  });
  const table = rows(store, 8, 10);
  done(store, byAmount);
  expect(order(store)).toEqual(['311', '313', '312', '310']);
  expect(rows(store, 8, 10)).toEqual(table);
  expect(hidden(store)).toEqual([10]);
});

test('a worksheet with a prefix and rows without numbers keeps its form', () => {
  const store = open({
    sheetXml: (xml) =>
      xml
        .replaceAll(/<(\/?)([a-zA-Z])/g, '<$1x:$2')
        .replace(' xmlns="', ' xmlns:x="')
        .replaceAll(/<x:row r="\d+"/g, '<x:row'),
  });
  done(store, byAmount);
  const data = child(xmlPartOf(store.package, BANK)!.root, 'x:sheetData');
  expect(children(data, 'x:row').map((r) => attr(children(r, 'x:c')[3], 'r'))).toEqual([
    'D1',
    'D2',
    'D3',
    'D4',
    'D5',
  ]);
  const amounts = [...savedXml(store).matchAll(/<x:c r="D[2-5]"[^>]*><x:v>(.*?)</g)];
  expect(amounts.map((m) => m[1])).toEqual(['374.94', '810', '1000', '1500']);
});
