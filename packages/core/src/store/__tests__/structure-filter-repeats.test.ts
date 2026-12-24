// Balances that repeat along a column or a row, on another sheet and at the two ends of a list with a
// sheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). Inside the list, a new
// record must not change the balance of an older record. A row below the list counts as the next
// record in each balance, or in none. Else the store must refuse it (`structure/record-ends.ts`).

import { describe, expect, test } from 'bun:test';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';
import { attr, child, children } from '../package/query.ts';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import { formulaOf, op, sheetRoot, storeOf } from './structure-helpers.ts';
import {
  AMOUNTS,
  NEW,
  after,
  book,
  chain,
  ends,
  insert,
  insertAt,
  outcomes,
  starts,
  type Cells,
  valueOf,
  label,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
type Form = (r: number) => string;
const each = (col: string, f: Form, rows = ROWS): Cells =>
  Object.fromEntries(rows.map((r) => [`${col}${r}`, f(r)]));
const set = (sheet: string, ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet,
  ref,
  value: { type: 'formula', text },
});
const pay = (at: number, value = NEW): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${at}`,
  value: { type: 'number', value },
});
const clear = (sheet: string, ref: string): WorkbookOp => ({ op: 'clearValues', sheet, ref });
type Store = ReturnType<typeof book>;
const reopened = (store: Store) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return read.pkg;
};
/** One edit: `ok`, or the refusal, which must write nothing and add no undo step. */
const edit = (store: Store, ...ops: WorkbookOp[]) => {
  const before = store.package;
  const could = store.canUndo;
  const r = store.transact(ops);
  if (!r.ok) expect([store.package === before, store.canUndo]).toEqual([true, could]);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
};
const values = (store: Store, sheet: string, refs: readonly string[]) => {
  const pkg = reopened(store);
  return refs.map((ref) => valueOf(pkg, sheet, ref));
};
const refs = (col: string, rows: readonly number[]) => rows.map((r) => `${col}${r}`);

/** The newest record first, on another sheet: the total without the records above its own. */
const newer: Form = (r) => `J$1-SUM(Bank!C$1:C${r - 1})`;
const TOTAL: Cells = { J1: 'SUM(Bank!C$1:C$5)' };

describe('a balance on another sheet', () => {
  const allEnd = ROWS.map((r) => ends(`Report!A${r}`));

  test('refuses when its total is in a cell of that sheet', () => {
    const at = (report: Cells, bank: Cells = {}, names = '') =>
      outcomes(() => book({ ...AMOUNTS, ...bank }, report, names ? { names } : {}));
    expect(at({ ...TOTAL, ...each('A', newer) })).toEqual(allEnd);
    // The first cell can hold the plain total. Then the total itself shows what the column does.
    const plain: Form = (r) => (r === 2 ? 'J$1' : `J$1-SUM(Bank!C$2:C${r - 1})`);
    expect(at({ ...TOTAL, ...each('A', plain) }).slice(1)).toEqual(
      [3, 4, 5].map((r) => ends(`Report!A${r}`))
    );
    expect(at({ J1: 'Bank!J1', ...each('A', plain) }, { J1: 'SUM(C$1:C$5)' }).slice(1)).toEqual(
      [3, 4, 5].map((r) => ends(`Report!A${r}`))
    );
    // A cell with no record in its range shows it for a total from any place.
    const names = '<definedName name="Paid">Bank!$C$1:$C$5</definedName>';
    const named: Form = (r) => `SUM(Paid)-SUM(Bank!C$1:C${r - 1})`;
    expect(at(each('A', named), {}, names)).toEqual(allEnd);
  });

  test('refuses for a filled column of opening balances, in each order and style', () => {
    const forms: readonly Form[] = [
      (r) => `SUM(Bank!C$1:C${r - 1})`,
      (r) => `SUM(Bank!C1:C${r - 1})`,
      (r) => `SUM(Bank!$C$1:$C$${r - 1})`,
      (r) => `J$2+SUM(Bank!C$1:C${r - 1})`,
    ];
    for (const f of forms)
      for (const by of [0, 3]) {
        const cells = Object.fromEntries(ROWS.map((r) => [`A${r + by}`, f(r)]));
        expect([f(4), by, ...outcomes(() => book(AMOUNTS, { J2: 5, ...cells }))]).toEqual([
          f(4),
          by,
          ...ROWS.map((r) => ends(`Report!A${r + by}`)),
        ]);
      }
    const newestFirst = each('A', (r) => `SUM(Bank!C${r + 1}:C$6)`);
    expect(outcomes(() => book(AMOUNTS, newestFirst))).toEqual([
      'ok',
      ...[2, 3, 4].map((r) => starts(`Report!A${r}`)),
    ]);
    // Below the list on the same sheet, a filled column is no different.
    const lower = Object.fromEntries(ROWS.map((r) => [`C${r + 10}`, `SUM(C$1:C${r - 1})`]));
    expect(outcomes(() => book({ ...AMOUNTS, ...lower }))).toEqual(
      ROWS.map((r) => ends(`Bank!C${r + 10}`))
    );
  });

  test('refuses also when each cell could include its own record', () => {
    const rest: Form = (r) => `J$1-SUM(Bank!C$1:C${r})`;
    const each3 = ['ok', ...[2, 3, 4].map((r) => ends(`Report!A${r}`))];
    for (const J1 of [500, 'SUM(Bank!C$1:C$5)'])
      for (const rows of [ROWS, [2, 3, 4]]) {
        const cells = { A1: label('Rest'), J1, ...each('A', rest, rows) };
        expect(outcomes(() => book(AMOUNTS, cells))).toEqual(each3);
      }
  });

  test('a total row with `$` below opening balances does not make them safe', () => {
    const cells = { ...each('A', (r) => `SUM(Bank!C$1:C${r - 1})`), A6: 'SUM(Bank!C$1:C$5)' };
    expect(outcomes(() => book(AMOUNTS, cells))).toEqual(allEnd);
  });

  test('a column below a typed amount refuses, and a link in its rows is named first', () => {
    // `SUM(Bank!C$2:C3)` in A4 can be the opening balance of row 4 or the balance of row 3. The two
    // columns hold the same references, so no edit of the range is right for both.
    const open: Cells = { A2: 0, ...each('A', (r) => `SUM(Bank!C$2:C${r - 1})`, [3, 4, 5]) };
    expect(outcomes(() => book(AMOUNTS, open)).slice(1)).toEqual(
      [3, 4, 5].map((r) => ends(`Report!A${r}`))
    );
    const labels = each('B', (r) => `Bank!B${r}`);
    expect(outcomes(() => book(AMOUNTS, { ...open, ...labels }))[2]).toBe(chain('Report!B3'));
  });

  test('the next step keeps each balance, and undo restores the formula', () => {
    for (const [f, again, want] of [
      [newer, `J$1-SUM(Bank!C$1:C4)`, [1150, 1140, 120, 80]],
      [(r: number) => `SUM(Bank!C$1:C${r - 1})`, 'SUM(Bank!C$1:C4)', [0, 10, 1030, 1070]],
    ] as const) {
      const store = book(AMOUNTS, { ...TOTAL, ...each('A', f) });
      const before = formulaOf(store.package, 'Report', 'A4');
      expect(edit(store, insert(4))).toBe(ends('Report!A4'));
      const steps = [clear('Report', 'A4'), insert(4), pay(4), set('Report', 'A4', again)];
      expect(edit(store, ...steps)).toBe('ok');
      expect(values(store, 'Report', refs('A', ROWS))).toEqual([...want]);
      // Another record at the same row is safe now.
      expect(edit(store, insert(4), pay(4, 1))).toBe('ok');
      store.undo();
      store.undo();
      expect(formulaOf(store.package, 'Report', 'A4')).toBe(before);
      expect(formulaOf(reopened(store), 'Report', 'A4')).toBe(before);
    }
  });
});

describe('a new first record', () => {
  const single: Form = (r) =>
    `SUM(C$1:C$5)${[2, 3, 4]
      .filter((k) => k < r)
      .map((k) => `-C${k}`)
      .join('')}`;
  const ranged: Form = (r) => (r === 2 ? 'SUM(C$1:C$5)' : `SUM(C$1:C$5)-SUM(C$2:C${r - 1})`);

  test('refuses a total less the newer records, as single cells or as a range from the first', () => {
    for (const col of ['D', 'G']) {
      const at = (f: Form, bank: Cells = {}) =>
        outcomes(() => book({ ...AMOUNTS, ...bank, ...each(col, f) }))[0];
      expect(at(single)).toBe(chain(`Bank!${col}3`));
      // An earlier check finds the total in a cell, from the next record.
      const inCell: Form = (r) => single(r).replace('SUM(C$1:C$5)', 'J$1');
      expect(at(inCell, { J1: 'SUM(C$1:C$5)' })).toBe(chain(`Bank!${col}4`));
      expect(at(ranged)).toBe(starts(`Bank!${col}3`));
      expect(at((r) => `SUM(C$1:C$5)-SUM(C$2:C${r})+C${r}`)?.startsWith('filter-')).toBe(true);
      expect(at((r) => `SUM(C$2:C${r})/SUM(C$1:C$5)`)).toBe(starts(`Bank!${col}2`));
    }
    const report = each('A', (r) => ranged(r).replace(/C\$\d:/g, 'Bank!$&'));
    expect(outcomes(() => book(AMOUNTS, report))[0]).toBe(starts('Report!A3'));
  });

  test('stays allowed for a comparison, a share, and one summary', () => {
    const T = 'SUM(C$1:C$5)';
    for (const f of [
      (r: number) => (r === 2 ? `C2/${T}` : `(C${r}-C${r - 1})/${T}`),
      (r: number) => `C${r}/${T}`,
      (r: number) => `SUM(C${r}:C$5)/${T}`,
      (r: number) => `SUM(C$1:C${r})/${T}`,
    ])
      expect([f(4), outcomes(() => book({ ...AMOUNTS, ...each('F', f) }))[0]]).toEqual([
        f(4),
        'ok',
      ]);
    for (const H3 of [`${T}-C2`, `${T}-SUM(C$2:C$3)`]) {
      const make = () => book({ ...AMOUNTS, H2: T, H3 });
      expect([H3, outcomes(make)[0]]).toEqual([H3, 'ok']);
      expect(valueOf(insertAt(make, 2).pkg!, 'Bank', 'H4')).toBe(H3.endsWith('C2') ? 1140 : 1120);
    }
  });

  test('the next step: a range that includes its own row takes each new first record', () => {
    for (const f of [single, ranged]) {
      const store = book({ ...AMOUNTS, ...each('D', f) });
      const old = values(store, 'Bank', refs('D', ROWS));
      const fill = ROWS.map((r) => set('Bank', `D${r}`, `SUM(C${r}:C$5)`));
      expect(edit(store, ...fill, insert(2), pay(2))).toBe('ok');
      expect(values(store, 'Bank', refs('D', [3, 4, 5, 6]))).toEqual(old);
      expect(edit(store, insert(2), pay(2, 1))).toBe('ok');
      expect(values(store, 'Bank', refs('D', [4, 5, 6, 7]))).toEqual(old);
      store.undo();
      store.undo();
      expect(formulaOf(store.package, 'Bank', 'D4')).toBe(f(4));
    }
  });
});

describe('a row directly below the last record', () => {
  const below = (cells: Cells, report: Cells = {}, at = 6) =>
    edit(book({ ...AMOUNTS, ...cells }, report), insert(at));
  /** The oldest record first: the total without the later records. */
  const later =
    (total: string, last = 6): Form =>
    (r) =>
      r + 1 > last ? total : `${total}-SUM(C${r + 1}:C$${last})`;

  test('is refused when the total and the subtracted range disagree about it', () => {
    for (const col of ['D', 'F']) {
      expect(below(each(col, later('SUM(C$1:C$5)')))).toBe(ends(`Bank!${col}2`));
      expect(below(each(col, later('SUM(C$1:C$6)')))).toBe(starts(`Bank!${col}5`));
      expect(below(each(col, later('SUM(C$1:C$30)')))).toBe(starts(`Bank!${col}5`));
      expect(below(each(col, later('SUM(C$1:C$30)', 5)))).toBe(ends(`Bank!${col}2`));
      const singles: Form = (r) =>
        `SUM(C$1:C$6)${ROWS.filter((k) => k > r)
          .map((k) => `-C${k}`)
          .join('')}`;
      expect(below(each(col, singles))).toBe(chain(`Bank!${col}2`));
      // Each older balance takes the row, and the last one does not.
      expect(below(each(col, (r) => `SUM(C${r + 1}:C$6)`))).toBe(starts(`Bank!${col}5`));
    }
    const on = (f: Form) => each('A', (r) => f(r).replace(/C\$1:|C\d:/g, 'Bank!$&'));
    expect(below({}, on(later('SUM(C$1:C$5)')))).toBe(ends('Report!A2'));
    expect(below({}, on(later('SUM(C$1:C$6)')))).toBe(starts('Report!A5'));
  });

  test('is refused with the name of the total when the total stops at the list', () => {
    const cells = each('D', later('J$1'));
    expect(below({ ...cells, J1: 'SUM(C$1:C$5)' })).toBe(ends('Bank!J1'));
    expect(below({ ...cells, J1: 'SUM(C$1:C$6)' })).toBe(starts('Bank!D5'));
    // With the total that the message asks for, only the last balance still needs its new range.
    const store = book({ ...AMOUNTS, ...cells, J1: 'SUM(C$1:C$6)' });
    const steps = [clear('Bank', 'D5'), insert(6), pay(6), set('Bank', 'D5', 'J$1-SUM(C6:C$7)')];
    expect(edit(store, ...steps)).toBe('ok');
    expect(values(store, 'Bank', refs('D', ROWS))).toEqual([10, 30, 70, 150]);
  });

  test('counts in each balance when each range takes it, and in none when none does', () => {
    const takes: Form = (r) => `SUM(C$1:C$30)-SUM(C$1:C${r - 1})`;
    const none: Form = (r) => `SUM(C$1:C$5)-SUM(C$1:C${r - 1})`;
    for (const [f, by] of [
      [takes, NEW],
      [none, 0],
      [(r: number) => `SUM(C${r}:C$6)`, NEW],
      [(r: number) => `SUM(C${r}:C$5)`, 0],
    ] as const) {
      const store = book({ ...AMOUNTS, ...each('D', f) });
      const old = values(store, 'Bank', refs('D', ROWS));
      expect([f(4), edit(store, insert(6), pay(6))]).toEqual([f(4), 'ok']);
      expect([f(4), ...values(store, 'Bank', refs('D', ROWS))]).toEqual([
        f(4),
        ...old.map((n) => n + by),
      ]);
      expect(attr(child(sheetRoot(store.package, 'Bank'), 'x:autoFilter'), 'ref')).toBe('A1:D5');
    }
  });

  test('is accepted for a check of two totals, a share, and a row further down', () => {
    expect(below({ H8: 'SUM(C$1:C$30)-SUM(C$1:C$5)' })).toBe('ok');
    expect(below({}, { A1: 'SUM(Bank!C$1:C$6)-SUM(Bank!C$1:C$5)' })).toBe('ok');
    expect(below(each('F', (r) => `SUM(C$1:C${r})/SUM(C$1:C$6)`))).toBe('ok');
    expect(below(each('F', (r) => `C${r}/SUM(C$1:C$6)`))).toBe('ok');
    for (const at of [7, 8]) expect(below(each('D', later('SUM(C$1:C$5)')), {}, at)).toBe('ok');
  });

  test('the row above the last record is the next step, and it takes the record', () => {
    const f = later('SUM(C$1:C$5)');
    const store = book({ ...AMOUNTS, ...each('D', f) });
    const steps = [
      clear('Bank', 'D4'),
      insert(5),
      pay(5),
      set('Bank', 'D4', later('SUM(C$1:C$6)', 7)(4)),
    ];
    expect(edit(store, ...steps)).toBe('ok');
    expect(values(store, 'Bank', refs('D', [2, 3, 4, 6]))).toEqual([10, 30, 70, 1150]);
  });
});

test('hidden records count in a balance, and they stay hidden after a refusal and an insert', () => {
  const make = (f: Form) =>
    storeOf({
      sheets: [
        {
          name: 'Bank',
          rows:
            row(1, [c('C1', 0), c('D1', 0)]) +
            ROWS.map((r) =>
              row(
                r,
                [c(`C${r}`, Number(AMOUNTS[`C${r}`])), c(`D${r}`, 0, { f: f(r) })],
                r === 3 ? 'hidden="1"' : ''
              )
            ).join(''),
          beforeMerges: '<autoFilter ref="C1:D5"/>',
        },
      ],
    });
  const hidden = (store: Store) =>
    children(child(sheetRoot(reopened(store), 'Bank'), 'x:sheetData'), 'x:row')
      .filter((r) => attr(r, 'hidden') === '1')
      .map((r) => attr(r, 'r'));
  const refused = make((r) => `SUM(C$1:C$5)-SUM(C$1:C${r - 1})`);
  expect(edit(refused, insert(4))).toBe(ends('Bank!D4'));
  expect(edit(refused, op('deleteRows', 'Bank', 3))).toBe('filter-hidden-record undefined');
  expect(hidden(refused)).toEqual(['3']);
  const safe = make((r) => `SUM(C$1:C$5)-SUM(C$1:C${r})+C${r}`);
  expect(edit(safe, insert(3), pay(3))).toBe('ok');
  expect(hidden(safe)).toEqual(['4']);
  expect(
    values(
      safe,
      'Bank',
      refs(
        'D',
        ROWS.map((r) => after(3, r))
      )
    )
  ).toEqual([1150, 140, 120, 80]);
});
