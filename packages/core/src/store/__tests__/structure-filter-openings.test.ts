// Opening and closing balances together, outside the records of a sheet filter (`x:autoFilter`,
// `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2). The opening balance of a record and the closing
// balance of the record before it have the same range, and a new record between the two belongs only
// in the opening balance. So the store must refuse the insert until the user has cleared both
// (`structure/record-ends.ts`).

import { describe, expect, test } from 'bun:test';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import type { WorkbookOp } from '../store/ops.ts';
import {
  AMOUNTS,
  NEW,
  book,
  clearNamed,
  ends,
  insert,
  insertAt,
  label,
  valueOf,
  type Cells,
} from './structure-filter-helpers.ts';

const ROWS = [2, 3, 4, 5];
const OUT: Cells = { D2: 1, D3: 2, D4: 4, D5: 8 };
const T = 'SUM(Bank!C$1:C$5)';
type Form = (last: number) => string;

/** A balance of the records up to the row `last`, in each arithmetic form and style of `$`. */
const FORMS: Record<string, Form> = {
  mixed: (n) => `SUM(Bank!C$1:C${n})`,
  relative: (n) => `SUM(Bank!C1:C${n})`,
  absolute: (n) => `SUM(Bank!$C$1:$C$${n})`,
  'opening amount': (n) => `J$1+SUM(Bank!C$1:C${n})`,
  negative: (n) => `-SUM(Bank!C$1:C${n})`,
  scaled: (n) => `SUM(Bank!C$1:C${n})*2`,
  net: (n) => `SUM(Bank!C$1:C${n})-SUM(Bank!D$1:D${n})`,
  'total less': (n) => `${T}-SUM(Bank!C$1:C${n})`,
  share: (n) => `SUM(Bank!C$1:C${n})/${T}`,
};

/** The cell `k` of the line `line`, down a column or along a row. */
type Place = (line: number, k: number) => string;
const down: Place = (line, k) => `${'ABC'[line]}${k + 2}`;
const across: Place = (line, k) => `${'ABCDEFGHI'[k]}${line + 20}`;
const lineOf = (place: Place, line: number, f: Form, lasts: readonly number[]): Cells =>
  Object.fromEntries(lasts.map((last, k) => [place(line, k), f(last)]));
const make = (cells: Cells) =>
  book(
    { ...AMOUNTS, ...OUT },
    { A1: label('Opening'), B1: label('Closing'), J1: 7, J2: 0, ...cells }
  );

/** Run a check for each form, in both directions. */
const all = (check: (f: Form, place: Place) => readonly [got: unknown, want: unknown]) => {
  for (const [name, f] of Object.entries(FORMS))
    for (const [way, place] of Object.entries({ down, across })) {
      const [got, want] = check(f, place);
      expect([name, way, got]).toEqual([name, way, want]);
    }
};
/** The cells that the store names, one after another, for an insert at each record. */
const named = (cells: Cells) => ROWS.map((at) => clearNamed(make(cells), at).sort());
const refs = (...cells: string[]) => cells.map((ref) => `Report!${ref}`).sort();

const edit = (store: ReturnType<typeof book>, ...ops: WorkbookOp[]) => {
  const r = store.transact(ops);
  return r.ok ? 'ok' : `${r.rejection.code} ${r.rejection.about?.name}`;
};
const pay = (at: number, value = NEW): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Bank',
  ref: `C${at}`,
  value: { type: 'number', value },
});
const enter = (ref: string, text: string): WorkbookOp => ({
  op: 'setCellValue',
  sheet: 'Report',
  ref,
  value: { type: 'formula', text },
});
const saved = (store: ReturnType<typeof book>, list: readonly string[]) => {
  const read = readXlsx(saveXlsx(store.package));
  if (!read.ok) throw new Error(JSON.stringify(read.error));
  return list.map((ref) => valueOf(read.pkg, 'Report', ref));
};

describe('opening and closing balances side by side', () => {
  const OPEN = [1, 2, 3, 4];

  test('each insert names the closing balance before the row and the opening balance after it', () => {
    for (const [open, close] of [
      [0, 1],
      [1, 0],
      [0, 2],
    ] as const)
      all((f, place) => [
        named({ ...lineOf(place, open, f, OPEN), ...lineOf(place, close, f, ROWS) }),
        ROWS.map((_, k) =>
          k === 0 ? refs(place(open, 0)) : refs(place(open, k), place(close, k - 1))
        ),
      ]);
  });

  test('a first opening balance that is typed, marked, or missing does not change this', () => {
    for (const place of [down, across])
      for (const first of [0, label('n/a'), undefined]) {
        const cells: Record<string, number | string> = {
          ...lineOf(place, 0, FORMS.mixed!, OPEN),
          ...lineOf(place, 1, FORMS.mixed!, ROWS),
        };
        if (first === undefined) delete cells[place(0, 0)];
        else cells[place(0, 0)] = first;
        expect(named(cells).slice(1)).toEqual(
          [1, 2, 3].map((k) => refs(place(0, k), place(1, k - 1)))
        );
      }
  });

  test('with the newest record first', () => {
    const open: Form = (r) => `SUM(Bank!C${r + 1}:C$6)`;
    const close: Form = (r) => `SUM(Bank!C${r}:C$6)`;
    for (const place of [down, across])
      expect(
        named({ ...lineOf(place, 0, open, ROWS), ...lineOf(place, 1, close, ROWS) }).slice(1)
      ).toEqual([1, 2, 3].map((k) => refs(place(0, k - 1), place(1, k))));
  });

  test('that take turns in one line', () => {
    for (const place of [down, across]) {
      const got = named(lineOf(place, 0, FORMS.mixed!, [2, 2, 3, 3, 4, 4, 5]));
      expect(got.slice(1)).toEqual([0, 2, 4].map((k) => refs(place(0, k), place(0, k + 1))));
    }
  });

  test('the steps of the message give the right balances, and undo restores them', () => {
    const cells = {
      ...lineOf(down, 0, FORMS.mixed!, OPEN),
      ...lineOf(down, 1, FORMS.mixed!, ROWS),
    };
    const store = make(cells);
    const before = saved(store, Object.keys(cells));
    expect(clearNamed(store, 5)).toEqual(refs('A5', 'B4').reverse());
    expect(edit(store, pay(5), enter('B4', 'SUM(Bank!C$1:C4)'))).toBe('ok');
    expect(edit(store, enter('A5', 'SUM(Bank!C$1:C5)'))).toBe('ok');
    expect(saved(store, ['A4', 'B4', 'A5', 'B5'])).toEqual([30, 70, 1070, 1150]);
    while (store.canUndo) store.undo();
    expect(saved(store, Object.keys(cells))).toEqual(before);
    // In one transaction, one undo step restores everything.
    const clear = (ref: string): WorkbookOp => ({ op: 'clearValues', sheet: 'Report', ref });
    const again = [enter('B4', 'SUM(Bank!C$1:C4)'), enter('A5', 'SUM(Bank!C$1:C5)')];
    expect(edit(store, clear('B4'), clear('A5'), insert(5), pay(5), ...again)).toBe('ok');
    expect(saved(store, ['A4', 'B4', 'A5', 'B5'])).toEqual([30, 70, 1070, 1150]);
    store.undo();
    expect([store.canUndo, saved(store, Object.keys(cells))]).toEqual([false, before]);
  });
});

describe('one line of balances', () => {
  test('is refused from the opening balance of the first record to the whole list', () => {
    all((f, place) => [
      named(lineOf(place, 0, f, [1, 2, 3, 4, 5])),
      [0, 1, 2, 3].map((k) => refs(place(0, k))),
    ]);
  });

  test('is refused when it covers only a part of the list, or the list twice', () => {
    for (const place of [down, across]) {
      expect(named(lineOf(place, 0, FORMS.mixed!, [4, 5]))[3]).toEqual(refs(place(0, 0)));
      expect(named(lineOf(place, 0, FORMS.mixed!, [...ROWS, ...ROWS]))[2]).toEqual(
        refs(place(0, 1), place(0, 5))
      );
      expect(named(lineOf(place, 0, FORMS.mixed!, [5, 4, 3, 2]))).toEqual([
        [],
        ...[3, 2, 1].map((k) => refs(place(0, k))),
      ]);
    }
  });

  test('is refused in a list with two records, except at the first one', () => {
    for (const place of [down, across]) {
      const two = () =>
        book(
          { C2: 10, C3: 20 },
          { A1: label('Closing'), ...lineOf(place, 0, FORMS.mixed!, [2, 3]) },
          { filter: '<autoFilter ref="A1:D3"/>' }
        );
      expect(clearNamed(two(), 3)).toEqual(refs(place(0, 0)));
      const { pkg } = insertAt(two, 2);
      expect([0, 1].map((k) => valueOf(pkg!, 'Report', place(0, k)))).toEqual([1010, 1030]);
    }
  });

  test('one cell with `$` before both rows is refused only next to its last record', () => {
    const store = make({ A2: 'SUM(Bank!$C$1:$C$4)' });
    for (const at of [2, 3, 4]) {
      expect(edit(store, insert(at))).toBe('ok');
      store.undo();
    }
    expect(edit(store, insert(5))).toBe(ends('Report!A2'));
  });
});
