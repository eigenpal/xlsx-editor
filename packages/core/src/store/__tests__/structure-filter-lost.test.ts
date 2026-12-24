// A deleted record of a worksheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2)
// whose cells hold amounts of other records (`structure/record-lost.ts`): the total of a group, or a
// payment in two parts. A range that takes such a cell shrinks with the row and shows no error, so
// the store refuses the delete. Each accepted delete is checked by the total that it leaves.

import { describe, expect, test } from 'bun:test';
import { WorkbookDocumentStore } from '../store/document-store.ts';
import { readXlsx } from '../package/package.ts';
import { saveXlsx } from '../package-write/save.ts';
import { op } from './structure-helpers.ts';
import { AMOUNTS, book, label, valueOf, type Cells } from './structure-filter-helpers.ts';

const refused = (reader: string, cause: string) => `filter-record-used ${reader} ${cause}`;
const remove = (at: number) => op('deleteRows', 'Bank', at);

/** Delete row `at`: the refusal, which must write nothing, or `ok`. */
function deleteAt(store: WorkbookDocumentStore, at: number): string {
  const before = store.package;
  const r = store.transact([remove(at)]);
  if (r.ok) return 'ok';
  expect(store.package).toBe(before);
  expect(store.canUndo).toBe(false);
  const { code, about, causeCell } = r.rejection;
  return [code, about?.name, causeCell].filter(Boolean).join(' ');
}
/** The outcome for each of the rows 2 to 5. */
const outcomes = (bank: Cells, report: Cells = {}, o: Parameters<typeof book>[2] = {}) =>
  [2, 3, 4, 5].map((at) => deleteAt(book({ ...AMOUNTS, ...bank }, report, o), at));

/** The totals of the rows 2 and 3, and of the rows 4 and 5. */
const GROUPS: Cells = { D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' };
const GRAND: Cells = { B2: 'SUM(Bank!D2:D5)' };
const B2 = 'Report!B2';

describe('the total of a group goes with its record', () => {
  test('so the store refuses it for a total of these totals', () => {
    const store = book({ ...AMOUNTS, ...GROUPS }, GRAND);
    expect(valueOf(store.package, 'Report', 'B2')).toBe(150);
    expect(outcomes(GROUPS, GRAND)).toEqual([
      'ok',
      refused(B2, 'Bank!D3'),
      'ok',
      refused(B2, 'Bank!D5'),
    ]);
    // The other two records leave the right total, also in the saved workbook.
    expect(deleteAt(store, 2)).toBe('ok');
    const read = readXlsx(saveXlsx(store.package));
    if (!read.ok) throw new Error('not read');
    expect(valueOf(read.pkg, 'Report', 'B2')).toBe(140);
    expect(store.undo().ok).toBe(true);
    expect(valueOf(store.package, 'Report', 'B2')).toBe(150);
  });

  const all = [refused(B2, 'Bank!D3'), refused(B2, 'Bank!D5')];
  const REST = ['ok', all[0]!, 'ok', all[1]!];
  test.each<[string, Cells, Cells]>([
    ['with the first record of the group', { D2: 'SUM(C2:C3)', D4: 'SUM(C4:C5)' }, GRAND],
    ['with fixed rows', { D3: 'SUM(C$2:C$3)', D5: 'SUM(C$4:C$5)' }, GRAND],
    ['through another column of its record', { ...GROUPS, E3: 'D3*2', E5: 'D5*2' }, GRAND],
  ])('%s', (_name, bank, report) => {
    const first = 'D2' in bank;
    expect(outcomes(bank, report)).toEqual(
      first ? [refused(B2, 'Bank!D2'), 'ok', refused(B2, 'Bank!D4'), 'ok'] : REST
    );
  });

  test('in single cells, which also keep the other record', () => {
    expect(outcomes({ D3: 'C2+C3', D5: 'C4+C5' }, GRAND)).toEqual([
      'filter-record-used Bank!D3',
      all[0]!,
      'filter-record-used Bank!D5',
      all[1]!,
    ]);
  });

  test('in each column that the range takes', () => {
    // The totals are in D, and their share in E and F.
    const wide: Cells = { D3: label('group'), F3: 'SUM(C2:C3)', F5: 'SUM(C4:C5)' };
    expect(outcomes(wide, { B2: 'SUM(Bank!D2:F5)' })).toEqual([
      'ok',
      refused(B2, 'Bank!F3'),
      'ok',
      refused(B2, 'Bank!F5'),
    ]);
    // A total over two columns of amounts.
    const two: Cells = { B2: 1, B3: 2, B4: 3, B5: 4, D3: 'SUM(B2:C3)', D5: 'SUM(B4:C5)' };
    expect(outcomes(two, GRAND)).toEqual(REST);
    // A formula of the next column that takes the totals through its own record.
    const chain: Cells = { ...GROUPS, E2: 'D2*1', E3: 'D3*1', E4: 'D4*1', E5: 'D5*1' };
    expect(outcomes(chain, { B2: 'SUM(Bank!E2:E5)' })).toEqual([
      'ok',
      refused(B2, 'Bank!E3'),
      'ok',
      refused(B2, 'Bank!E5'),
    ]);
  });

  test('of a shared formula, for a reader on each sheet and in a defined name', () => {
    const shared: Cells = {
      D3: '<f t="shared" si="0" ref="D3:D5">SUM(C2:C3)</f>',
      D5: '<f t="shared" si="0"/>',
    };
    expect(outcomes(shared, GRAND)).toEqual(REST);
    expect(outcomes({ ...GROUPS, D9: 'SUM(D2:D5)' })[1]).toBe(refused('Bank!D9', 'Bank!D3'));
    const names = '<definedName name="Paid">SUM(Bank!$D$2:$D$5)</definedName>';
    expect(outcomes(GROUPS, {}, { names })[1]).toBe(refused('Paid', 'Bank!D3'));
    // The names that the format gives are no totals (`ST_DefinedName`, `_xlnm.`).
    const area =
      '<definedName name="_xlnm.Print_Area" localSheetId="0">Bank!$A$1:$D$5</definedName>';
    expect(outcomes(GROUPS, {}, { names: area })).toEqual(['ok', 'ok', 'ok', 'ok']);
  });
});

describe('a payment in two parts', () => {
  // The first record of a payment holds the sum of its two parts.
  const SPLIT: Cells = { E2: 'C2+C3', E4: 'C4', E5: 'C5' };
  test('keeps the record that holds its sum', () => {
    const store = book({ ...AMOUNTS, ...SPLIT }, { B2: 'SUM(Bank!E2:E5)' });
    expect(valueOf(store.package, 'Report', 'B2')).toBe(150);
    // The sum names C3 alone, so that record stays too.
    expect(outcomes(SPLIT, { B2: 'SUM(Bank!E2:E5)' })).toEqual([
      refused(B2, 'Bank!E2'),
      'filter-record-used Bank!E2',
      'ok',
      'ok',
    ]);
  });

  test('goes when its other part is empty, a text, or in another column of the range', () => {
    const last = { E2: 'C2+C3' };
    const to = (c3: number | string | undefined, report: string) => {
      const { C3: _amount, ...rest } = AMOUNTS;
      const bank = { ...rest, ...(c3 !== undefined && { C3: c3 }), ...last };
      return deleteAt(book(bank, { B2: report }), 2);
    };
    expect(to(20, 'SUM(Bank!E2:E5)')).toBe(refused(B2, 'Bank!E2'));
    expect(to(undefined, 'SUM(Bank!E2:E5)')).toBe('ok');
    expect(to(label('none'), 'SUM(Bank!E2:E5)')).toBe('ok');
    expect(to(20, 'SUM(Bank!C2:E5)')).toBe('ok');
  });
});

describe('the record goes when the amounts of other records stay in the range', () => {
  const OK = ['ok', 'ok', 'ok', 'ok'];
  const fill = (text: (r: number) => string): Cells =>
    Object.fromEntries([2, 3, 4, 5].map((r) => [`D${r}`, text(r)]));
  test.each<[string, Cells]>([
    ['a balance from the header row', fill((r) => `SUM(C$1:C${r})`)],
    ['a balance to the last record', fill((r) => `SUM(C${r}:C$5)`)],
    ['a share of the total', fill((r) => `C${r}/SUM(C$2:C$5)`)],
    ['a rank', fill((r) => `RANK(C${r},C$2:C$5)`)],
    ['a window of rows', fill((r) => `SUM(C${r - 1}:C${r})`)],
  ])('%s', (_name, bank) => {
    // The first and the last record can hold an end of the range, which has its own refusal.
    expect(outcomes(bank, { B2: 'MAX(Bank!D2:D5)' }).slice(1, 3)).toEqual(OK.slice(1, 3));
  });

  test('a range that takes the amounts and the totals, and one that counts the records', () => {
    expect(outcomes(GROUPS, { B2: 'SUM(Bank!C2:D5)' })).toEqual(OK);
    for (const reader of ['COUNT(Bank!D2:D5)', 'MATCH(1,Bank!D2:D5,0)', 'ROWS(Bank!D2:D5)'])
      expect(outcomes(GROUPS, { B2: reader })).toEqual(OK);
    // The amounts still go with a count in a larger formula.
    expect(outcomes(GROUPS, { B2: 'SUM(Bank!D2:D5)/COUNT(Bank!D2:D5)' })[1]).toBe(
      refused(B2, 'Bank!D3')
    );
  });

  test('a net amount of its own record, and a typed amount', () => {
    expect(outcomes({ B2: 1, B3: 2, B4: 3, B5: 4, ...fill((r) => `C${r}-B${r}`) }, GRAND)).toEqual(
      OK
    );
    expect(outcomes({ D3: 30, D5: 120 }, GRAND)).toEqual(OK);
  });
});

describe('a long list', () => {
  const last = 401;
  const filter = `<autoFilter ref="A1:D${last}"/>`;
  const list = (text: (r: number) => string | undefined) => {
    const cells: Record<string, number | string> = {};
    for (let r = 2; r <= last; r += 1) {
      cells[`C${r}`] = 1;
      const f = text(r);
      if (f !== undefined) cells[`D${r}`] = f;
    }
    return book(cells, { B2: `MAX(Bank!D2:D${last})` }, { filter });
  };

  test('with a running balance loses each record', () => {
    const balance = (r: number) => `SUM(C$1:C${r})`;
    for (const at of [3, 200, last - 1]) expect(deleteAt(list(balance), at)).toBe('ok');
  });

  test('keeps a record with more separate amounts than the store follows', () => {
    // Rows 2 and 3 take the same amounts, from every second row.
    const sum = (count: number) =>
      Array.from({ length: count }, (_, k) => `C$${2 * k + 5}:C$${2 * k + 5}`).join(',');
    const twice = (count: number) => list((r) => (r < 4 ? `SUM(${sum(count)})` : undefined));
    expect(deleteAt(twice(60), 2)).toBe('ok');
    expect(deleteAt(twice(70), 2)).toBe(refused(B2, 'Bank!D2'));
  });
});
