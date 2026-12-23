// What `sortWorksheetFilter` refuses (change `workbook-table-editing`, task 2.2). Each refusal
// leaves the package object, the revision and the history as they were
// (`worksheet-filter-helpers.ts`, `refusal`).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { WorkbookOp } from '../store/ops.ts';
import {
  AMOUNT,
  INVOICE,
  clear,
  done,
  open,
  refusal,
  set,
  type BankOptions,
} from './worksheet-filter-helpers.ts';

const sort = (keys: unknown, more: object = {}) =>
  ({ op: 'sortWorksheetFilter', sheet: 'Bank', keys, ...more }) as WorkbookOp;
const byAmount = sort([{ colId: AMOUNT }]);
const why = (o: BankOptions, op: WorkbookOp = byAmount) => {
  const r = refusal(open(o), op);
  return [r.code, r.subject];
};

describe('the keys', () => {
  test('a key that is not a column of the range, or not a key', () => {
    const bad: readonly (readonly [unknown, string, string])[] = [
      [[], 'bad-value', 'Bank!A1:D5'],
      [undefined, 'bad-value', 'Bank!A1:D5'],
      [[null], 'bad-value', 'Bank!A1:D5'],
      [[{ column: 1 }], 'bad-value', 'Bank!A1:D5'],
      [[{ colId: 1.5 }], 'bad-value', 'Bank!A1:D5'],
      [[{ colId: 1, descending: 'yes' }], 'bad-value', 'Bank!A1:D5'],
      [[{ colId: 1, order: 1 }], 'bad-value', 'Bank!A1:D5'],
      [Array.from({ length: 65 }, (_, colId) => ({ colId })), 'bad-value', 'Bank!A1:D5'],
      [[{ colId: 2 }, { colId: 2 }], 'bad-value', 'Bank!A1:D5[C]'],
      [[{ colId: 4 }], 'table-unknown', 'Bank!A1:D5[#4]'],
      [[{ colId: -1 }], 'table-unknown', 'Bank!A1:D5[#-1]'],
    ];
    for (const [keys, code, subject] of bad) expect(why({}, sort(keys))).toEqual([code, subject]);
    expect(why({}, sort([{ colId: 1 }], { caseSensitive: 1 }))[0]).toBe('bad-value');
  });

  test('a key with a formula, whose stored result can be old', () => {
    const cells = { D4: c('D4', 1000, { f: '500*2' }) };
    expect(why({ cells })).toEqual(['table-unverified', 'Bank!D4']);
    expect(open({ cells }).transact([sort([{ colId: INVOICE, descending: true }])]).ok).toBe(true);
  });

  test('more than 100,000 stored records', () => {
    let after = '';
    for (let r = 6; r <= 100_002; r += 1) after += `<row r="${r}"/>`;
    expect(why({ ref: 'A1:D1048576', after })[0]).toBe('range-too-large');
  });
});

describe('the filter', () => {
  test('no filter, and a filter that does not verify', () => {
    expect(why({ element: '' })).toEqual(['table-unknown', 'Bank']);
    expect(why({ ref: 'A1:D1' })).toEqual(['table-unverified', 'Bank!A1:D1']);
    expect(why({ element: '<autoFilter ref="A1:D5"/><autoFilter ref="A1:D5"/>' })).toEqual([
      'table-unverified',
      'Bank!A1:D5',
    ]);
    expect(why({ filter: '<extLst><ext uri="u"/></extLst>' })[0]).toBe('table-unverified');
  });

  test('a sort state in the filter, whatever it names, and one of the sheet on the records', () => {
    for (const ref of ['A2:D5', 'A2:D3', 'H20:H30', '']) {
      const r = refusal(
        open({ filter: `<sortState ref="${ref}"><sortCondition ref="D2:D5"/></sortState>` }),
        byAmount
      );
      expect([r.code, r.detail]).toEqual([
        'table-unverified',
        'the worksheet filter holds a sort state, which would describe an old order',
      ]);
      expect(r.about).toEqual({ kind: 'filter', name: 'Bank', range: 'A1:D5' });
    }
    const beside = (ref: string) => ({
      element: `<autoFilter ref="A1:D5"/><sortState ref="${ref}"/>`,
    });
    expect(why(beside('A2:D5'))).toEqual(['table-unverified', 'Bank']);
    expect(open(beside('A20:D25')).transact([byAmount]).ok).toBe(true);
  });

  test('the filter of a custom view on the same rows', () => {
    const view = (ref: string): BankOptions => ({
      element: `<autoFilter ref="A1:D5"/><customSheetViews><customSheetView guid="{00000000-0000-0000-0000-000000000001}"><autoFilter ref="${ref}"/></customSheetView></customSheetViews>`,
    });
    expect(why(view('A1:D5'))).toEqual(['table-unverified', 'Bank']);
    expect(open(view('A20:D25')).transact([byAmount]).ok).toBe(true);
  });

  test('criteria, as the last reason, and a clear makes the sort possible', () => {
    const store = done(open(), set(INVOICE, ['INV-1005']));
    const r = refusal(store, byAmount);
    expect([r.code, r.about]).toEqual([
      'table-unverified',
      { kind: 'filter', name: 'Bank', range: 'A1:D5' },
    ]);
    done(store, clear(), byAmount);
    // A criterion that the store does not evaluate refuses too.
    const top = '<filterColumn colId="3"><top10 val="2"/></filterColumn>';
    expect(refusal(open({ filter: top }), byAmount).about?.kind).toBe('filter');
    // A filter column with a hidden button and no criterion hides nothing.
    const button = '<filterColumn colId="3" hiddenButton="1"/>';
    expect(open({ filter: button }).transact([byAmount]).ok).toBe(true);
    // Another reason comes first, so the message about the filter is never half of the answer.
    const both = done(open({ other: 'Bank!D5' }), set(INVOICE, ['INV-1005']));
    expect(refusal(both, byAmount).subject).toBe('Invoices!E1');
  });
});

describe('content of the rows', () => {
  const cases: readonly (readonly [string, BankOptions, string])[] = [
    [
      'a protected sheet, also when it permits a sort',
      { protection: '<sheetProtection sheet="1" sort="0" autoFilter="0"/>' },
      'locked',
    ],
    [
      'a protected range on a record',
      { protection: '<protectedRanges><protectedRange name="p" sqref="D3"/></protectedRanges>' },
      'locked',
    ],
    [
      'a note cell beside a record',
      { cells: { D3: c('D3', 1) + c('E3', 'check') } },
      'table-unverified',
    ],
    ['a record in an outline group', { rows: { 3: 'outlineLevel="1"' } }, 'table-unverified'],
    ['a merged range of a record', { merges: ['B3:C3'] }, 'table-overlap'],
    ['a merged range beside the records', { merges: ['F3:G3'] }, 'table-overlap'],
    [
      'an array formula in a record',
      { cells: { A3: '<c r="A3"><f t="array" ref="A3">1+1</f><v>2</v></c>' } },
      'table-overlap',
    ],
    ['a table beside the records', { tables: [['F2:F5', '']] }, 'table-overlap'],
    ['a table inside the range', { tables: [['D5:D7', '']] }, 'table-unverified'],
    [
      'a scenario that writes to a payment',
      {
        protection:
          '<scenarios><scenario name="s" count="1"><inputCells r="D3" val="1"/></scenario></scenarios>',
      },
      'table-unverified',
    ],
    [
      'a link of one payment',
      {
        after: '',
        sheetXml: (x) =>
          x.replace(
            '</autoFilter>',
            '</autoFilter><hyperlinks><hyperlink ref="B3" location="Invoices!A1"/></hyperlinks>'
          ),
      },
      'table-unverified',
    ],
  ];
  for (const [name, o, code] of cases) test(name, () => expect(why(o)[0]).toBe(code));

  test('a scenario on another cell stays', () => {
    const o = {
      protection:
        '<scenarios><scenario name="s" count="1"><inputCells r="H9" val="1"/></scenario></scenarios>',
    };
    expect(open(o).transact([byAmount]).ok).toBe(true);
  });
});

describe('formulas', () => {
  test('a formula of another sheet that can read one payment', () => {
    for (const other of [
      'Bank!D5',
      'SUM(Bank!D2:D3)',
      'SUM(Bank!D4:D9)',
      'INDEX(Bank!D2:D5,1)',
      'OFFSET(Bank!D1,1,0)',
      'INDIRECT("Bank!D"&2)',
      'SUMIF(Bank!C:C,A2,Bank!D:D)',
      'Bank!D2:D5',
      'SUM(Bank!D2:D5',
    ])
      expect([other, ...why({ other })]).toEqual([other, 'table-reference', 'Invoices!E1']);
  });

  test('a name for some of the payments, or for a filter range that ends before them', () => {
    const names = '<definedName name="First">Bank!$D$2</definedName>';
    expect(why({ names })).toEqual(['table-reference', 'the defined name First']);
    // `_xlnm._FilterDatabase` (18.2.5) names A1:D5. It would not name every record of A1:D7.
    expect(why({ ref: 'A1:D7' })[0]).toBe('table-reference');
    const every = '<definedName name="Every">Bank!$D$2:$D$5</definedName>';
    expect(open({ names: every }).transact([byAmount]).ok).toBe(true);
  });

  test('a formula of a payment that reads another row, another sheet or the current table row', () => {
    for (const f of [
      'D3+D2',
      'SUM(D$2:D2)',
      'Invoices!B2',
      '[@Amount]*2',
      'List[@Amount]*2',
      'List[[#This Row],[Amount]]',
      'D2:D5',
      'Rate*D2',
    ])
      expect([f, ...why({ cells: { A2: c('A2', 1, { f }) } })]).toEqual([
        f,
        'table-unverified',
        'Bank!A2',
      ]);
  });

  test('a shared formula in a payment', () => {
    const cells = {
      A2: '<c r="A2"><f t="shared" ref="A2:A3" si="0">D2*2</f><v>1</v></c>',
      A3: '<c r="A3"><f t="shared" si="0"/><v>1</v></c>',
    };
    // The records are read in their new order, so the cell of the payment 311 comes first.
    expect(why({ cells })).toEqual(['table-unverified', 'Bank!A3']);
  });
});

test('a cell of a payment that is written twice', () => {
  expect(why({ after: row(4, [c('A4', 1)]) })).toEqual(['invalid-sheet', 'Bank']);
});
