// The steps of a refused insert for a total that adds its amounts in parts, such as `F2+SUM(F3:F5)`
// (`SUM`, ECMA-376 Part 1, 18.17.7.306; `+` and `*`, 18.17.2.2). A new row next to a part is in no
// reference, so the old text with its new row numbers misses the payment and shows no error.
//
// Each test enters only what the editor says. The value of a total comes from the saved formulas
// (`valueOf`), and not from the reader that the editor uses.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { parseCellRef } from '../../store/index.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  mount,
  reopen,
  said,
  saved,
  strip,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

type Cells = Readonly<Record<string, string | number>>;
const AMOUNTS = [10, 20, 40, 80];
const net = (r: number) => `C${r}*2-C${r}`;

interface List {
  /** The rows with a payment. The other ones hold only a name. */
  readonly paid?: readonly number[];
  readonly last?: number;
  readonly title?: string | number;
}
/** Bank with the filter A1:D5, an amount in C, its net amount in F, and `cells`, and Report. */
function list(cells: Cells, { paid = [2, 3, 4, 5], last = 5, title = 'Net' }: List = {}) {
  const own = (sheet: string, r: number) =>
    Object.entries(cells).flatMap(([name, v]) => {
      const [on, ref] = name.includes('!') ? name.split('!') : ['Bank', name];
      if (on !== sheet || !ref!.endsWith(String(r)) || parseCellRef(ref!)!.row !== r - 1) return [];
      return [[ref!, v] as const];
    });
  const rowOf = (
    sheet: string,
    r: number,
    first: readonly (readonly [string, string | number])[]
  ) =>
    row(
      r,
      [...first, ...own(sheet, r)]
        .sort(([a], [b]) => parseCellRef(a)!.col - parseCellRef(b)!.col)
        .map(([ref, v]) =>
          typeof v === 'number' || r === 1 || (sheet === 'Bank' && ref.startsWith('B'))
            ? c(ref, v)
            : c(ref, 0, { f: v })
        )
    );
  const rows = [...Array(9).keys()].map((k) => k + 1);
  return mount(
    buildXlsx({
      sheets: [
        {
          name: 'Bank',
          rows: rows
            .map((r) => {
              if (r === 1)
                return rowOf('Bank', r, [
                  ['B1', 'Payment'],
                  ['C1', 'Amount'],
                  ['F1', title],
                ]);
              if (r > last) return rowOf('Bank', r, []);
              const isPaid = paid.includes(r);
              const amounts = isPaid
                ? ([
                    [`C${r}`, AMOUNTS[r - 2]!],
                    [`F${r}`, net(r)],
                  ] as const)
                : [];
              return rowOf('Bank', r, [[`B${r}`, `Payment ${r}`], ...amounts]);
            })
            .join(''),
          beforeMerges: `<autoFilter ref="A1:D${last}"/>`,
        },
        { name: 'Report', rows: rows.map((r) => rowOf('Report', r, [])).join('') },
      ],
    })
  );
}

const steps = (e: Editor) => e.v.snapshot().insertSteps;
const at = (name: string) => {
  const [sheet, ref] = name.split('!') as [string, string];
  const { row: r, col } = parseCellRef(ref)!;
  return [sheet === 'Bank' ? BANK : REPORT, r + 1, col] as const;
};
const value = (e: Editor, name: string) => saved(e.v, ...(name.split('!') as [string, string]));

/** Clear each cell that refuses a row above `r`, insert the row, and enter the payment of 1000. */
function insert(e: Editor, r: number): string[] {
  const cleared: string[] = [];
  while (!e.insert(r).ok) {
    const { about, unchangeable } = e.v.snapshot().refusal!;
    expect(unchangeable).toBeUndefined();
    expect(cleared).not.toContain(about!.name!);
    cleared.push(about!.name!);
    e.clear(...at(about!.name!));
  }
  e.enter(BANK, r, 2, '1000');
  e.enter(BANK, r, 5, `=${net(r)}`);
  return cleared;
}
/** The two answers for the one cleared cell. The text of the notice must have both of them. */
function answers(e: Editor) {
  const { cells, formulas, cellFormulas } = steps(e)!;
  expect(cells).toHaveLength(1);
  const { opening, closing } = formulas ?? cellFormulas![0]!;
  for (const text of [opening, closing]) expect(said(e.v)).toContain(`enter ${text}`);
  return { cell: cells[0]!, opening: opening!, closing: closing! };
}

describe('a total with an empty first payment', () => {
  const PAID = { paid: [3, 4, 5] };

  test('gets a formula with the new row, and the saved total has the payment one time', async () => {
    const e = await list({ H3: 'F2+SUM(F3:F5)' }, PAID);
    expect(value(e, 'Bank!H3')).toBe(140);
    expect(insert(e, 2)).toEqual(['Bank!H3']);
    const { cell, opening, closing } = answers(e);
    expect([cell, opening, closing]).toEqual(['Bank!H4', '=F2+F3+SUM(F4:F6)', '=F3+SUM(F4:F6)']);
    e.enter(...at(cell), opening);
    expect(said(e.v)).toBeNull();
    expect(value(e, cell)).toBe(1140);
    const again = await reopen(e.v);
    expect(value(again, cell)).toBe(1140);
    for (let k = 0; k < 5; k += 1) expect(e.v.undo().ok).toBe(true);
    expect(e.v.snapshot().canUndo).toBe(false);
    expect(value(e, 'Bank!H3')).toBe(140);
  });

  test('first asks for the net amount of the new row', async () => {
    const e = await list({ H3: 'F2+SUM(F3:F5)' }, PAID);
    e.insert(2);
    e.clear(BANK, 3, 7);
    expect(e.insert(2).ok).toBe(true);
    expect(said(e.v)).toContain('To count it, first enter =C2*2-C2 in Bank!F2.');
    // The formula goes in before the net amount, so the notice asks for that amount again.
    e.enter(BANK, 2, 2, '1000');
    e.enter(BANK, 4, 7, '=F2+F3+SUM(F4:F6)');
    expect(said(e.v)).toContain('Enter =C2*2-C2 in Bank!F2.');
    e.enter(BANK, 2, 5, '=C2*2-C2');
    expect(said(e.v)).toBeNull();
    expect(value(e, 'Bank!H4')).toBe(1140);
  });
});

describe('each formula of the steps does what the text says', () => {
  const TOTALS: readonly (readonly [text: string, factor: number])[] = [
    ['F2+F3+F4+F5', 1],
    ['F2+SUM(F3:F5)', 1],
    ['SUM(F2:F3)+SUM(F4:F5)', 1],
    ['SUM(F2:F4)+F5', 1],
    ['SUM(F2,F3:F5)', 1],
    ['F2*2+SUM(F3:F5)*2', 2],
    ['2*F2+2*F3+2*F4+2*F5', 2],
    ['SUM(F2:F4)*2+F5*2', 2],
    ['$F$2*2+$F$3*2+$F$4*2+$F$5*2', 2],
    ['F2*$J$1+SUM(F3:F5)*$J$1', 3],
  ];
  const LISTS = {
    full: [2, 3, 4, 5],
    'no first': [3, 4, 5],
    'no third': [2, 3, 5],
    'no last': [2, 3, 4],
  };
  for (const [name, paid] of Object.entries(LISTS))
    for (const [text, factor] of TOTALS)
      test(`${text}, ${name} payment`, async () => {
        const sum = paid.reduce((n, r) => n + AMOUNTS[r - 2]!, 0) * factor;
        for (const r of [2, 3, 4, 5]) {
          const e = await list({ H8: text, J1: 3 }, { paid });
          expect(value(e, 'Bank!H8')).toBe(sum);
          const header = e.insert(r).ok ? undefined : e.v.snapshot().refusal!.headerTotal;
          if (header) {
            expect(strip(e.v).refusal).toContain(`enter ${header.formula} there`);
            expect(header.cell).toBe(`Bank!F${r}`);
            e.enter(BANK, 8, 7, header.formula);
            expect(value(e, 'Bank!H8')).toBe(sum);
            expect(e.insert(r).ok).toBe(true);
            e.enter(BANK, r, 2, '1000');
            e.enter(...at(header.cell), `=${net(r)}`);
            expect([r, value(e, 'Bank!H9')]).toEqual([r, sum + 1000 * factor]);
          }
          while (e.v.snapshot().canUndo) e.v.undo();
          if (insert(e, r).length > 0) {
            const { cell, opening, closing } = answers(e);
            e.enter(...at(cell), closing);
            expect([r, said(e.v), value(e, cell)]).toEqual([r, null, sum]);
            e.v.undo();
            e.enter(...at(cell), opening);
            expect(said(e.v)).toBeNull();
          }
          // The text with the row, or a range that the new row went into.
          expect([r, value(e, 'Bank!H9')]).toEqual([r, sum + 1000 * factor]);
        }
      });
});

describe('a cleared formula with no certain answer', () => {
  /** Different factors do not show which one the new row needs. */
  const MIXED = { H3: 'F2*2+SUM(F3:F5)*3' };
  const REVIEW =
    'The editor cannot confirm that Bank!H4 counts row 2, so the new amount can be missing. Check the result. If the amount belongs there, change the formula. If not, close this notice.';
  const moved = async () => {
    const e = await list(MIXED);
    expect(insert(e, 2)).toEqual(['Bank!H3']);
    return e;
  };

  test('says that the text does not name the new row, and keeps a warning after it is entered', async () => {
    const e = await moved();
    expect(steps(e)!.cellFormulas).toEqual([{ cell: 'Bank!H4', moved: '=F3*2+SUM(F4:F6)*3' }]);
    expect(said(e.v)).toContain('It does not name row 2. Check if the new amount belongs');
    e.enter(BANK, 4, 7, '=F3*2+SUM(F4:F6)*3');
    expect(steps(e)).toEqual({ step: 'check', sheet: 'Bank', row: 2, cells: ['Bank!H4'] });
    expect(said(e.v)).toContain(REVIEW);
    expect(strip(e.v).on.find((n) => n.id === 'insertSteps')!.brief).toBe(
      'A formula can leave out the new row.'
    );
    // An edit of another cell does not end it.
    e.enter(REPORT, 1, 0, '5');
    expect(said(e.v)).toContain(REVIEW);
    // Undo asks for the formula again, and redo brings the warning back.
    e.v.undo();
    e.v.undo();
    expect(steps(e)!.step).toBe('fill');
    e.v.redo();
    expect(said(e.v)).toContain(REVIEW);
    e.enter(BANK, 4, 7, '=F2*2+F3*2+SUM(F4:F6)*3');
    expect(said(e.v)).toBeNull();
    expect(value(e, 'Bank!H4')).toBe(2000 + 20 + 140 * 3);
  });

  test('keeps the warning with its cell through a row edit and another new record', async () => {
    const e = await moved();
    e.enter(BANK, 4, 7, '=F3*2+SUM(F4:F6)*3');
    e.go(BANK, 1, 0);
    expect(e.v.insertRows().ok).toBe(true);
    expect(steps(e)).toMatchObject({ step: 'check', row: 3, cells: ['Bank!H5'] });
    // The next record goes inside the range of the total, so nothing refuses it.
    expect(e.insert(6).ok).toBe(true);
    expect(steps(e)).toMatchObject({ step: 'check', row: 3, cells: ['Bank!H5'] });
    e.enter(BANK, 5, 7, '=(F3+F4)*2+SUM(F5:F8)*3');
    expect(said(e.v)).toBeNull();
  });

  test('ends when the user closes it, or enters a value', async () => {
    const e = await moved();
    e.enter(BANK, 4, 7, '=F3*2+SUM(F4:F6)*3');
    e.v.dismissRowNotice('insertSteps');
    expect(said(e.v)).toBeNull();
    e.enter(REPORT, 1, 0, '5');
    expect(said(e.v)).toBeNull();
    const typed = await moved();
    typed.enter(BANK, 4, 7, 'not used');
    expect(said(typed.v)).toBeNull();
  });

  test('has the warning also when the text is too long to show', async () => {
    const long = (first: number) =>
      [...Array(4).keys()].map((k) => `SUM(F${first + k}:F${first + k})*1000000`).join('+');
    const e = await list({ H8: long(2) });
    expect(insert(e, 2)).toEqual(['Bank!H8']);
    expect(steps(e)!.cellFormulas).toBeUndefined();
    expect(said(e.v)).toContain('Count the new amount only if it belongs there.');
    // The noted text leaves out the last record.
    e.enter(BANK, 9, 7, `=${long(2)}`);
    expect(steps(e)).toMatchObject({ step: 'fill', old: ['Bank!H9'] });
    expect(said(e.v)).toContain('Bank!H9 still has the old row numbers.');
    e.enter(BANK, 9, 7, `=${long(3)}`);
    expect(said(e.v)).toContain('The editor cannot confirm that Bank!H9 counts row 2');
    e.enter(BANK, 9, 7, `=${long(2)}+SUM(F6:F6)*1000000`);
    expect(said(e.v)).toBeNull();
  });

  test('has no warning when the formula takes the row through another total', async () => {
    const e = await moved();
    e.enter(BANK, 7, 9, '=SUM(F$1:F6)');
    e.enter(BANK, 4, 7, '=J7');
    expect(said(e.v)).toBeNull();
  });
});

describe('a total of two scaled parts', () => {
  test('that the editor cannot follow gives the reason before the user clears a cell', async () => {
    for (const paid of [
      [2, 3, 4, 5],
      [3, 4, 5],
    ]) {
      const e = await list({ H2: 'F2*2', H3: 'SUM(F3:F5)*2', H4: 'H2+H3' }, { paid });
      const said: string[] = [];
      for (let k = 0; k < 2; k += 1) {
        expect(e.insert(2).ok).toBe(false);
        expect(e.v.snapshot().refusal).toMatchObject({
          unchangeable: 'unclear-total',
          causeCell: 'Bank!H3',
          about: { name: 'Bank!H4' },
        });
        said.push(strip(e.v).refusal!);
        // The answer after a clear is the same one.
        if (k === 0) e.clear(BANK, 4, 7);
      }
      expect(said[1]).toBe(said[0]!);
      expect(said[0]).not.toContain('clear');
      e.v.undo();
      expect(value(e, 'Bank!H4')).toBe(paid.length === 4 ? 300 : 280);
    }
  });

  test('with one record in each part goes in, and gives the part of the new row', async () => {
    for (const paid of [[2, 3], [3]]) {
      const cells = { H2: 'F2*2', H3: 'F3*2', H4: 'H2+H3' };
      const e = await list(cells, { paid, last: 3 });
      const old = value(e, 'Bank!H4');
      expect(insert(e, 2)).toEqual(['Bank!H4']);
      expect(said(e.v)).toContain('To count it, first enter =F2*2 in Bank!H2.');
      e.enter(BANK, 2, 7, '=F2*2');
      const { cell, opening } = answers(e);
      e.enter(...at(cell), opening);
      expect(said(e.v)).toBeNull();
      expect(value(e, cell)).toBe(old + 2000);
    }
  });
});

describe('the formula from the header row', () => {
  const example = async (cells: Cells, options?: List, r = 2) => {
    const e = await list(cells, options);
    expect(e.insert(r).ok).toBe(false);
    return e.v.snapshot().refusal!.headerTotal;
  };

  test('is in the message for a total of the whole list, also on another sheet', async () => {
    const e = await list({ H3: 'F2+SUM(F3:F5)' });
    expect(e.insert(2).ok).toBe(false);
    const text =
      'No row was inserted: the formula in Bank!H3 reads single rows and would skip it. To count each new row, enter =SUM(F$1:F5) there, insert again, and fill in Bank!F2. Or note the present formula, clear its cell, and insert again.';
    expect(strip(e.v).refusal).toBe(text);
    // The steps say the same on another sheet.
    e.go(REPORT, 1, 0);
    expect(said(e.v)).toStartWith(text);
    expect(await example({ 'Report!B2': 'Bank!F2+SUM(Bank!F3:F5)' })).toEqual({
      formula: '=SUM(Bank!F$1:F5)',
      cell: 'Bank!F2',
    });
  });

  test('is absent when the range would give another result', async () => {
    // The header holds a number, a record is not in the total, and two factors.
    expect(await example({ H3: 'F2+SUM(F3:F5)' }, { title: 2026 })).toBeUndefined();
    expect(await example({ H3: 'F2+F3+F4' })).toBeUndefined();
    expect(await example({ H3: 'F2*2+SUM(F3:F5)*3' })).toBeUndefined();
  });
});

test('a summary of other cells beside the list stays as it is', async () => {
  for (const paid of [
    [2, 3, 4, 5],
    [3, 4, 5],
  ]) {
    const e = await list(
      {
        ...{ H3: 'SUM(F$1:F5)', J2: 3, J3: 4, J4: 5 },
        ...{ K3: 'J2+SUM(J3:J4)', K4: 'J2*2+J3*2' },
      },
      { paid }
    );
    const old = value(e, 'Bank!H3');
    expect(insert(e, 2)).toEqual([]);
    expect(said(e.v)).toBeNull();
    expect(['H4', 'K4', 'K5'].map((ref) => value(e, `Bank!${ref}`))).toEqual([old + 1000, 12, 14]);
  }
});
