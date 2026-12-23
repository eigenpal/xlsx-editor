// The readers of a worksheet filter (change `workbook-table-editing`, task 2.3): the distinct
// values of a column, and the records that a user does not see because their row has no height
// (`x:row/@ht`, `CT_Row`, ECMA-376 Part 1, 18.3.1.73, and `x:sheetFormatPr`, 18.3.1.81).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { hiddenLinesOf } from '../../editor/sheet-facts.ts';
import type { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorksheetFilterOp } from '../table-edit/worksheet-filter-ops.ts';
import { tableEditWorkTestRecorder } from '../table-edit/table-edit-work.ts';
import {
  AMOUNT,
  BANK,
  INVOICE,
  PAYMENT,
  clear,
  done,
  open,
  refusal,
  reload,
  savedXml,
  set,
  show,
  type BankOptions,
} from './worksheet-filter-helpers.ts';

const sort = (confirm = false): WorksheetFilterOp => ({
  op: 'sortWorksheetFilter',
  sheet: 'Bank',
  keys: [{ colId: AMOUNT }],
  ...(confirm ? { confirm: 'move-hidden-rows' } : {}),
});
const items = (store: WorkbookDocumentStore, colId: number, page = {}) => {
  const r = store.worksheetFilterItems({ sheet: 'Bank', colId, ...page });
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return r.value;
};
const unseen = (store: WorkbookDocumentStore) => {
  const r = store.worksheetRowVisibility({ sheet: 'Bank' });
  if (!r.ok) throw new Error(JSON.stringify(r.rejection));
  return r.value.rows.map((x) => [x.row + 1, x.reason]);
};

describe('the values of a column', () => {
  test('texts and blanks have counts, and a number column says where its first number is', () => {
    const store = open({ cells: { B4: '' } });
    expect(items(store, PAYMENT)).toEqual({
      criterion: 'none',
      records: 4,
      total: 3,
      offset: 0,
      items: ['PAY-310', 'PAY-311', 'PAY-313'].map((text) => ({
        text,
        count: 1,
        shown: true,
        available: 1,
      })),
      blank: { count: 1, shown: true, available: 1 },
      text: { count: 3, first: 'Bank!B2' },
      other: { count: 0 },
      stale: { count: 0 },
    });
    expect(items(store, AMOUNT)).toMatchObject({
      total: 0,
      text: { count: 0 },
      other: { count: 4, first: 'Bank!D2' },
    });
  });

  test('the counts follow a filter of another column, and a page reads no row again', () => {
    const store = done(open(), set(INVOICE, ['INV-1001', 'INV-1005']));
    const list = items(store, PAYMENT);
    expect(list.items.map((i) => i.available)).toEqual([1, 0, 0, 1]);
    const work = tableEditWorkTestRecorder();
    work.reset();
    expect(items(store, PAYMENT, { offset: 1, limit: 2 }).items.map((i) => i.text)).toEqual([
      'PAY-311',
      'PAY-312',
    ]);
    expect(work.snapshot()).toMatchObject({ filterSummaryBuilds: 0, filterSummaryHits: 1 });
    // Another column and another revision are not the kept list.
    expect(items(store, INVOICE).items[0]).toMatchObject({ text: 'INV-1001', shown: true });
    done(store, clear());
    expect(items(store, PAYMENT).items.map((i) => i.available)).toEqual([1, 1, 1, 1]);
  });

  test('a range of the whole grid costs the stored rows, and counts the missing ones as blank', () => {
    const work = tableEditWorkTestRecorder();
    const cost = (ref: string) => {
      const store = open({ ref, filterName: '$A$1:$D$1048576' });
      work.reset();
      const list = items(store, PAYMENT);
      return { cells: work.snapshot().filterItemCells, blank: list.blank.count };
    };
    expect(cost('A1:D5')).toEqual({ cells: 4, blank: 0 });
    expect(cost('A1:D1048576')).toEqual({ cells: 4, blank: 1_048_571 });
  });

  test('a column outside the range, a bad page and an uncertain filter give the reason', () => {
    const code = (o: BankOptions, colId: number, page = {}) => {
      const r = open(o).worksheetFilterItems({ sheet: 'Bank', colId, ...page });
      return r.ok ? 'ok' : r.rejection.code;
    };
    expect(code({}, 4)).toBe('table-unknown');
    expect(code({}, -1)).toBe('table-unknown');
    expect(code({}, 1.5)).toBe('bad-value');
    expect(code({}, 1, { limit: 1001 })).toBe('bad-value');
    expect(code({ element: '' }, 1)).toBe('table-unknown');
    expect(code({ ref: 'A1:D1' }, 1)).toBe('table-unverified');
    expect(code({ protection: '<sheetProtection sheet="1"/>' }, 1)).toBe('ok');
  });
});

describe('records with no height', () => {
  const FLAT = { rows: { 4: 'ht="0" customHeight="1"' } };
  const defaults = (attrs: string): BankOptions => ({
    sheetXml: (xml) => {
      const format = `<sheetFormatPr ${attrs}/>`;
      return /<sheetFormatPr[^>]*\/>/.test(xml)
        ? xml.replace(/<sheetFormatPr[^>]*\/>/, format)
        : xml.replace('<sheetData>', `${format}<sheetData>`);
    },
  });

  test('a sort asks before it moves one, and a clear or a show does not change its height', () => {
    const store = open(FLAT);
    expect(unseen(store)).toEqual([[4, 'height']]);
    const asked = refusal(store, sort());
    expect(asked.code).toBe('table-destructive');
    expect(asked.detail).toStartWith('1 of the records are hidden or have no height');
    done(store, sort(true));
    // PAY-312 has the third amount, so its row stays in place with its height.
    expect(unseen(store)).toEqual([[4, 'height']]);
    expect(savedXml(store)).toContain('<row r="4" ht="0" customHeight="1">');
    done(store, set(INVOICE, ['INV-1004']), clear(), show);
    expect(unseen(store)).toEqual([[4, 'height']]);
    expect(unseen(reload(store))).toEqual([[4, 'height']]);
  });

  test('a hidden row with no height is a hidden row first', () => {
    const store = open({ rows: { 4: 'ht="0" customHeight="1" hidden="1"' } });
    expect(unseen(store)).toEqual([[4, 'stored']]);
    done(store, show);
    expect(unseen(store)).toEqual([[4, 'height']]);
  });

  test('a filter of the list counts no record that has no height', () => {
    const counts = (store: WorkbookDocumentStore) =>
      items(store, INVOICE).items.map((i) => i.available);
    const store = open(FLAT);
    expect(counts(store)).toEqual([1, 1, 0, 1]);
    // The filter of the session hides the row too, and a clear still cannot show it.
    done(store, set(INVOICE, ['INV-1001']));
    expect(unseen(store).find(([r]) => r === 4)).toEqual([4, 'filter']);
    expect(counts(store)).toEqual([1, 1, 0, 1]);
    done(store, clear());
    expect(unseen(store)).toEqual([[4, 'height']]);
  });

  test('a table on the same rows gives the same records with no height', () => {
    const store = open({ ...FLAT, tables: [['F1:F5', '']] });
    const inTable = () => {
      const r = store.tableRowVisibility({ sheet: 'Bank', table: 'Side0' });
      return r.ok ? r.value.rows.map((x) => [x.row + 1, x.reason.kind]) : r.rejection.code;
    };
    expect(unseen(store)).toEqual([[4, 'height']]);
    expect(inTable()).toEqual([[4, 'height']]);
    expect(unseen(store)).toEqual([[4, 'height']]);
  });

  test('the default height of the sheet applies to a row without its own', () => {
    const all = open(defaults('defaultRowHeight="0" customHeight="1"'));
    expect(unseen(all)).toHaveLength(4);
    expect(refusal(all, sort()).code).toBe('table-destructive');
    // A default that is not custom is not the height of a row.
    expect(unseen(open(defaults('defaultRowHeight="0"')))).toEqual([]);
  });

  test('the rule is the one of the grid', () => {
    for (const o of [
      FLAT,
      { rows: { 3: 'ht="0.5"', 4: 'ht="1"', 5: 'ht="x"' } },
      { rows: { 2: 'ht="15"', 3: 'hidden="1"' } },
      defaults('defaultRowHeight="0" customHeight="1"'),
      defaults('defaultRowHeight="0"'),
    ] satisfies BankOptions[]) {
      const store = open(o);
      const { row: hides } = hiddenLinesOf(store.package, BANK);
      expect(unseen(store).map(([r]) => r)).toEqual([2, 3, 4, 5].filter((r) => hides(r - 1)));
    }
  });

  test('a record outside the range, and an order that stays, ask nothing', () => {
    const outside = open({ after: row(7, [c('D7', 1)], 'ht="0" customHeight="1"') });
    expect(outside.transact([sort()]).ok).toBe(true);
    const store = done(open(FLAT), sort(true));
    expect(store.transact([sort()]).ok).toBe(true);
    expect(store.revision).toBe(1);
  });
});
