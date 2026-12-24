// Repeated balances outside the records of a sheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376
// Part 1, 18.3.1.2). `SUM(Bank!C$2:C3)` can be the closing balance of row 3 or the opening balance of
// row 4, and a new record at row 4 belongs only in the second one. The cells around the balance can
// not show which one it is, so the store must refuse the insert and write nothing
// (`structure/record-ends.ts`). A balance in the rows of the records has the row of its record.

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import type { WorkbookOp } from '../store/ops.ts';
import {
  AMOUNTS,
  NEW,
  book,
  chain,
  clearNamed,
  ends,
  insert,
  insertAt,
  label,
  outcomes,
  valueOf,
  type Cells,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const OK = ['ok', 'ok', 'ok', 'ok'];
type Form = (last: number) => string;
const first: Form = (n) => `SUM(Bank!C$2:C${n})`;
const headed: Form = (n) => `SUM(Bank!C$1:C${n})`;
const FORMS: readonly Form[] = [
  headed,
  first,
  (n) => `SUM(Bank!C2:C${n})`,
  (n) => `SUM(Bank!$C$2:$C$${n})`,
  (n) => `J$9+SUM(Bank!C$2:C${n})`,
  (n) => `SUM(Bank!C$1:C$5)-SUM(Bank!C$1:C${n})`,
  (n) => `SUM(Bank!C$1:C${n})/SUM(Bank!C$1:C$5)`,
];
/** The cell `k` of a line and its neighbor `side`, down a column or along a row. */
type Place = (k: number, side?: number) => string;
const down: Place = (k, side = 0) => `${'ABCDEFG'[side + 3]}${k + 1}`;
const across: Place = (k, side = 0) => `${'ABCDEFGHIJ'[k]}${side + 24}`;
const PLACES = [down, across];
/** The balances to the rows 2 to 5, from the cell `from` of a line. */
const line = (place: Place, from: number, f: Form): Cells =>
  Object.fromEntries(ROWS.map((last, k) => [place(from + k), f(last)]));
const at = (place: Place, side: number, cells: readonly (string | number | undefined)[]): Cells =>
  Object.fromEntries(cells.flatMap((v, k) => (v === undefined ? [] : [[place(k, side), v]])));
/** The insert at each record below the first one, as the code, the kind, and the named cell. */
const later = (cells: Cells, bank: Cells = {}) =>
  [3, 4, 5].map((row) => {
    const { refused } = insertAt(() => book({ ...AMOUNTS, ...bank }, { J9: 7, ...cells }), row);
    return refused ? `${refused.code} ${refused.about?.kind} ${refused.about?.name}` : 'ok';
  });
const unclear = (place: Place, from: number) =>
  [0, 1, 2].map((k) => `filter-range-end unclear-balance Report!${place(from + k)}`);
const edit = (store: WorkbookDocumentStore, ...ops: WorkbookOp[]) => {
  const r = store.transact(ops);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.kind} ${r.rejection.about?.name}`;
};
const formula = (ref: string, text: string, sheet = 'Report'): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'formula', text },
});
const pay = (row: number, value = NEW): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${row}`,
  value: { type: 'number', value },
});
/** The values of cells of Report in the saved and reopened workbook. */
const saved = (store: WorkbookDocumentStore, refs: readonly string[]) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return refs.map((ref) => valueOf(read.pkg, 'Report', ref));
};

describe('the cells around a repeated balance prove nothing', () => {
  const names = ['Stationery', 'Courier', 'Cleaning', 'Repairs'].map(label);
  const dates = [46357, 46360, 46363, 46366];
  /** The number of cells before the first balance, with the other cells of the table. */
  const TABLES: Record<string, readonly [from: number, (place: Place) => Cells]> = {
    'at the edge of the sheet': [0, () => ({})],
    'a header': [1, (p) => at(p, 0, [label('Closing balance')])],
    'a header that says opening': [1, (p) => at(p, 0, [label('Opening balance')])],
    'a header, with the names of the records': [
      1,
      (p) => ({ ...at(p, 0, [label('Balance')]), ...at(p, 1, [label('Payment'), ...names]) }),
    ],
    'a header, with the dates of the records': [
      1,
      (p) => ({ ...at(p, 0, [label('Balance')]), ...at(p, -1, [label('Date'), ...dates]) }),
    ],
    'names and no header': [2, (p) => at(p, 1, [undefined, undefined, ...names])],
    'dates and no header': [2, (p) => at(p, 1, [undefined, undefined, ...dates])],
    'an empty cell': [2, (p) => at(p, 0, [label('Balance')])],
    'a mark': [2, (p) => at(p, 0, [label('Balance'), label('n/a')])],
    'another text': [2, (p) => at(p, 0, [undefined, label('start of year')])],
    'a typed amount': [2, (p) => at(p, 0, [label('Balance'), 0])],
    'a derived amount': [2, (p) => at(p, 0, [label('Balance'), 'J9-SUM(Bank!C$1:C$5)'])],
    'a total after it': [1, (p) => ({ [p(6)]: 'SUM(Bank!C$1:C$5)' })],
  };

  for (const [what, [from, table]] of Object.entries(TABLES))
    test(`${what}: each insert next to a balance is refused`, () => {
      const bank = Object.fromEntries(
        ROWS.flatMap((r, k) => [
          [`A${r}`, dates[k]!],
          [`B${r}`, names[k]!],
        ])
      );
      for (const place of PLACES)
        for (const f of FORMS)
          expect([f(3), ...later({ ...table(place), ...line(place, from, f) }, bank)]).toEqual([
            f(3),
            ...unclear(place, from),
          ]);
    });

  test('a label of the last record can belong to the new record too', () => {
    // A balance for each day, or for each month. The late payment has the same day as Courier, so it
    // belongs in the balance of that day. No reference and no label shows it before the insert.
    const bank = Object.fromEntries(ROWS.map((r, k) => [`A${r}`, dates[k]!]));
    const days = { ...line(down, 1, headed), ...at(down, -1, [label('Day'), ...dates]) };
    const store = book({ ...AMOUNTS, ...bank }, days);
    expect(clearNamed(store, 4)).toEqual(['Report!D3']);
    expect(edit(store, pay(4), formula('D3', headed(4)))).toBe('ok');
    expect(saved(store, ['D2', 'D3', 'D4', 'D5'])).toEqual([10, 1030, 1070, 1150]);
  });

  test('with the newest record first, and below the list on the same sheet', () => {
    const newest: Form = (n) => `SUM(Bank!C${n}:C$5)`;
    for (const place of PLACES)
      expect(later({ [place(0)]: label('Balance'), ...line(place, 1, newest) })).toEqual(
        [1, 2, 3].map((k) => `filter-range-start unclear-balance Report!${place(k + 1)}`)
      );
    const lower = Object.fromEntries(ROWS.map((n) => [`G${n + 10}`, `SUM(C$2:C${n})`]));
    expect(outcomes(() => book({ ...AMOUNTS, G11: label('Balance'), ...lower })).slice(1)).toEqual(
      [2, 3, 4].map((n) => ends(`Bank!G${n + 10}`))
    );
  });

  test('a balance of a group that starts inside the list', () => {
    // The opening balances of rows 4 to 6, without the first record.
    const group = Object.fromEntries([3, 4, 5].map((n) => [`A${n + 1}`, `SUM(Bank!C$3:C${n})`]));
    expect(later(group).slice(1)).toEqual([
      'filter-range-end unclear-balance Report!A4',
      'filter-range-end unclear-balance Report!A5',
    ]);
    const start = Object.fromEntries([2, 3, 4].map((n) => [`A${n}`, `SUM(Bank!C${n}:C$4)`]));
    expect(later(start)).toEqual([
      'filter-range-start unclear-balance Report!A3',
      'filter-range-start unclear-balance Report!A4',
      'filter-range-end cell Report!A2',
    ]);
  });
});

describe('inserts that change no balance next to them stay allowed', () => {
  test('at the first record, when each range starts at the header row', () => {
    for (const place of PLACES) {
      const { pkg } = insertAt(() => book(AMOUNTS, line(place, 0, headed)), 2);
      expect(ROWS.map((_, k) => valueOf(pkg!, 'Report', place(k)))).toEqual([
        1010, 1030, 1070, 1150,
      ]);
    }
  });

  test('inside the records of one step', () => {
    // The balance at the end of each month. November has the rows 3 and 4.
    const cells = { A2: headed(2), A3: headed(4), A4: headed(5) };
    expect(later(cells)).toEqual([
      'filter-range-end cell Report!A2',
      'ok',
      'filter-range-end unclear-balance Report!A3',
    ]);
    const { pkg } = insertAt(() => book(AMOUNTS, cells), 4);
    expect(['A2', 'A3', 'A4'].map((ref) => valueOf(pkg!, 'Report', ref))).toEqual([10, 1070, 1150]);
  });

  test('beside the records, where the row shows the record of each balance', () => {
    for (const col of ['D', 'G']) {
      const cells = Object.fromEntries(ROWS.map((r) => [`${col}${r}`, `SUM(C$1:C${r})`]));
      expect(outcomes(() => book({ ...AMOUNTS, ...cells }))).toEqual(OK);
      const { pkg } = insertAt(() => book({ ...AMOUNTS, ...cells }), 4);
      expect([2, 3, 5, 6].map((r) => valueOf(pkg!, 'Bank', `${col}${r}`))).toEqual([
        10, 30, 1070, 1150,
      ]);
    }
  });
});

/** The closing balances in column B of Report. */
const close = Object.fromEntries(ROWS.map((n) => [`B${n}`, headed(n)]));

describe('links to a balance', () => {
  test('opening balances that link to the closing balance above', () => {
    const cells = { A2: 0, A3: 'B2', A4: 'B3', A5: 'B4', ...close };
    expect(later(cells)).toEqual(
      [2, 3, 4].map((r) => `filter-range-end unclear-balance Report!B${r}`)
    );
    // The closing balance of row 3 stays the same, and a new line holds the balances of the new
    // record. The link of the next opening balance then goes to that line.
    const store = book(AMOUNTS, cells);
    expect(clearNamed(store, 4)).toEqual(['Report!B3']);
    const steps = [
      pay(4),
      formula('B3', headed(3)),
      { op: 'insertRows', sheet: 'Report', start: 4, count: 1 } as const,
      formula('A4', 'B3'),
      formula('B4', headed(4)),
      formula('A5', 'B4'),
    ];
    expect(edit(store, ...steps)).toBe('ok');
    const refs = [3, 4, 5, 6].flatMap((r) => [`A${r}`, `B${r}`]);
    expect(saved(store, refs)).toEqual([10, 30, 30, 1030, 1030, 1070, 1070, 1150]);
    for (let k = 0; k < 3; k += 1) store.undo();
    expect(store.canUndo).toBe(false);
    expect(saved(store, ['A4', 'B3', 'B4'])).toEqual([30, 30, 70]);
  });

  test('to a filled balance beside the list, also after an empty column and with `$`', () => {
    for (const col of ['E', 'G'])
      for (const link of [`Bank!${col}#`, `Bank!$${col}$#`, `ROUND(Bank!${col}#,2)`]) {
        const bank = Object.fromEntries(ROWS.map((r) => [`${col}${r}`, `SUM(C$1:C${r})`]));
        for (const place of PLACES) {
          const open = at(place, 0, [0, ...[2, 3, 4].map((r) => link.replace('#', String(r)))]);
          const got = outcomes(() => book({ ...AMOUNTS, ...bank }, open)).slice(1);
          // `A3` of the opening balances is next to row 4.
          const [, , b, c] = [0, 1, 2, 3].map((k) => chain(`Report!${place(k)}`));
          expect([link, ...got]).toEqual([link, b, b, c]);
        }
      }
  });

  test('to a balance through another column of its record', () => {
    const bank = Object.fromEntries(
      ROWS.flatMap((r) => [
        [`G${r}`, `SUM(C$1:C${r})`],
        [`H${r}`, `G${r}*1`],
      ])
    );
    const open = { A2: 0, A3: 'Bank!H2', A4: 'Bank!H3', A5: 'Bank!H4' };
    expect(outcomes(() => book({ ...AMOUNTS, ...bank }, open))[2]).toBe(chain('Report!A4'));
  });

  describe('one link with no other link next to it', () => {
    const balances = (f: (r: number) => string, col = 'D') =>
      Object.fromEntries(ROWS.map((r) => [`${col}${r}`, f(r)]));
    const oldest = balances((r) => `SUM(C$1:C${r})`);
    const newest = balances((r) => `SUM(C${r}:C$5)`);
    const link = (name: string) => `filter-record-chain unclear-balance ${name}`;
    /** The insert at each of the rows 2 to 5, with the kind of the refusal. */
    const all = (bank: Cells, report: Cells) =>
      ROWS.map((row) => {
        const { refused } = insertAt(() => book({ ...AMOUNTS, ...bank }, report), row);
        return refused ? `${refused.code} ${refused.about?.kind} ${refused.about?.name}` : 'ok';
      });

    test('a statement for one payment refuses a payment above it, and the steps keep it right', () => {
      const statement = { B2: 'Bank!D3', B3: 'Bank!C4', B4: 'B2+B3' };
      expect(all(oldest, statement)).toEqual(['ok', 'ok', link('Report!B2'), 'ok']);
      const store = book({ ...AMOUNTS, ...oldest }, statement);
      expect(saved(store, ['B2', 'B3', 'B4'])).toEqual([30, 40, 70]);
      expect(clearNamed(store, 4)).toEqual(['Report!B2']);
      const steps = [pay(4), formula('D4', 'SUM(C$1:C4)', 'Bank'), formula('B2', 'Bank!D4')];
      expect(edit(store, ...steps)).toBe('ok');
      expect(saved(store, ['B2', 'B3', 'B4'])).toEqual([1030, 40, 1070]);
    });

    test('in each form of the link, in a defined name, and beside or below the list', () => {
      for (const f of ['Bank!$D$3', 'ROUND(Bank!D3,2)', 'J1+Bank!D3', '-Bank!D3', 'SUM(Bank!D3)'])
        expect([f, ...all(oldest, { B2: f })]).toEqual([f, 'ok', 'ok', link('Report!B2'), 'ok']);
      // An empty row between the links hides each one from the check of neighbor cells.
      const apart = { A1: 0, A3: 'Bank!D2', A5: 'Bank!D3', A7: 'Bank!D4' };
      expect(all(oldest, apart)).toEqual([
        'ok',
        ...['A3', 'A5', 'A7'].map((r) => link(`Report!${r}`)),
      ]);
      expect(all({ ...oldest, H2: 'D3' }, {})[2]).toBe(link('Bank!H2'));
      expect(all({ ...oldest, H5: 'D3' }, {})[2]).toBe(link('Bank!H5'));
      expect(all({ ...oldest, G9: 'D3' }, {})[2]).toBe(link('Bank!G9'));
      const names = '<definedName name="Opening">Bank!$D$3</definedName>';
      const named = (at: number) =>
        insertAt(() => book({ ...AMOUNTS, ...oldest }, { B2: 'Opening' }, { names }), at).refused;
      expect(named(4)).toMatchObject({
        code: 'filter-record-chain',
        about: { kind: 'defined-name', name: 'Opening' },
      });
      expect([2, 3, 5].map((at) => named(at))).toEqual([undefined, undefined, undefined]);
    });

    test('to each form of a balance that stays without the record', () => {
      const through = {
        ...balances((r) => `SUM(C$1:C${r})`, 'G'),
        ...balances((r) => `G${r}*1`, 'H'),
      };
      expect(all(through, { B2: 'Bank!H3' })[2]).toBe(link('Report!B2'));
      expect(
        all(
          balances((r) => `J$1-SUM(C$1:C${r})`),
          { B2: 'Bank!D3' }
        )[2]
      ).toBe(link('Report!B2'));
      // Two balances are not a filled column, but the first one still stops above the new row.
      const two = { D3: 'SUM(C$1:C3)', D4: 'SUM(C$1:C4)' };
      expect(all(two, { B2: 'Bank!D3' })[2]).toBe(link('Report!B2'));
    });

    test('with the newest record first, the balance below the new row stays without it', () => {
      const rest = balances((r) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`);
      for (const bank of [newest, rest]) {
        expect(all(bank, { B2: 'Bank!D4' })).toEqual(['ok', 'ok', link('Report!B2'), 'ok']);
        const { pkg } = insertAt(() => book({ ...AMOUNTS, ...bank }, { B2: 'Bank!D3' }), 4);
        expect(valueOf(pkg!, 'Report', 'B2')).toBe(1140);
      }
    });

    test('to a balance that takes the record, and to another record, stays allowed', () => {
      // The value of the link after the insert at the rows 2 to 5: the first record, and each later one.
      for (const [f, want] of [
        ['Bank!D5', [1150, 1150, 1150, 1150]],
        ['Bank!D4', [1070, 1070, 1070, undefined]],
        ['Bank!D3', [1030, 1030, undefined, 30]],
        ['Bank!D2', [1010, undefined, 10, 10]],
      ] as const)
        expect([
          f,
          ...ROWS.map((at) => {
            const { pkg } = insertAt(() => book({ ...AMOUNTS, ...oldest }, { B2: f }), at);
            return pkg && valueOf(pkg, 'Report', 'B2');
          }),
        ]).toEqual([f, ...want]);
      expect(all(oldest, { B2: 'Bank!C3' })).toEqual(OK);
    });

    test('many links read each balance once', () => {
      const links = Object.fromEntries(
        Array.from({ length: 400 }, (_, k) => [`B${2 * k + 1}`, 'Bank!D5'])
      );
      expect(all(oldest, links)).toEqual(OK);
      expect(all(oldest, { ...links, D9: 'Bank!D3' })[2]).toBe(link('Report!D9'));
    });
  });

  test('to totals beside the list stay allowed', () => {
    const bank = { H2: 'SUM(C$1:C$5)', H3: 'SUM(D$1:D$5)', H4: 'H2-H3' };
    const links = { A1: 'Bank!H2', A2: 'Bank!H3', A3: 'Bank!H4' };
    expect(outcomes(() => book({ ...AMOUNTS, ...bank }, links))).toEqual(OK);
  });
});

describe('the refusal', () => {
  const gap = { D1: label('Opening'), ...line(down, 2, first) };

  test('names the balance and says that it has two meanings', () => {
    const { about, subject, detail } = insertAt(() => book(AMOUNTS, gap), 4).refused!;
    expect(about).toEqual({ kind: 'unclear-balance', name: 'Report!D4' });
    expect([subject, detail]).toEqual([
      'Report!D4',
      'Report!D4: a range ends directly above the new record, so it would leave it out; it can be an opening balance or a closing balance',
    ]);
  });

  test('has a next step that keeps each balance right, for both meanings', () => {
    for (const [last, D4] of [
      [4, 1030],
      [3, 30],
    ] as const) {
      const store = book(AMOUNTS, gap);
      const before = saveXlsx(store.package);
      expect(edit(store, insert(4))).toBe('filter-range-end unclear-balance Report!D4');
      expect([saveXlsx(store.package), store.canUndo]).toEqual([before, false]);
      const clear = { op: 'clearValues', sheet: 'Report', ref: 'D4' } as const;
      expect(edit(store, clear, insert(4), pay(4), formula('D4', first(last)))).toBe('ok');
      expect(saved(store, ['D3', 'D4', 'D5', 'D6'])).toEqual([10, D4, 1070, 1150]);
      store.undo();
      expect(saved(store, ['D3', 'D4', 'D5', 'D6'])).toEqual([10, 30, 70, 150]);
    }
  });

  test('names each balance that has the same range, one after another', () => {
    // Opening balances in A, closing balances in B.
    const cells = Object.fromEntries(
      ROWS.flatMap((r) => [
        [`A${r}`, headed(r - 1)],
        [`B${r}`, headed(r)],
      ])
    );
    const store = book(AMOUNTS, cells);
    expect(clearNamed(store, 4)).toEqual(['Report!B3', 'Report!A4']);
    expect(edit(store, pay(4), formula('B3', headed(3)), formula('A4', headed(4)))).toBe('ok');
    expect(saved(store, ['A3', 'B3', 'A4', 'B4', 'A5', 'B5'])).toEqual([
      10, 30, 1030, 1070, 1070, 1150,
    ]);
  });

  test('comes back for a second record at the same row, and the balances stay right', () => {
    const store = book(AMOUNTS, { B1: label('Closing'), ...close });
    for (const [k, value] of [1000, 200].entries()) {
      expect(clearNamed(store, 4)).toEqual(['Report!B3']);
      expect(edit(store, pay(4, value), formula('B3', headed(3)))).toBe('ok');
      expect(saved(store, ['B2', 'B3', 'B4', 'B5'])).toEqual(
        k === 0 ? [10, 30, 1070, 1150] : [10, 30, 1270, 1350]
      );
    }
    // One row lower, the next balance takes the record, and no balance ends there.
    expect(edit(store, insert(5), pay(5, 1))).toBe('ok');
    expect(saved(store, ['B3', 'B4', 'B5'])).toEqual([30, 1271, 1351]);
  });
});
