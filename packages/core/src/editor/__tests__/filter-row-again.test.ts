// The formulas that the steps of a refused insert give for each cleared cell (`filter-row-steps.ts`,
// `againForms`). The user noted the old text. After the insert its row numbers are wrong, and a
// range that the user enters as it was leaves out payments with no sign (A1-style references,
// ECMA-376 Part 1, 18.17.2.3.1). So each test here enters only what the notice gives.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { parseCellRef } from '../../store/index.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  mount,
  said,
  saved,
  strip,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

type Cells = Readonly<Record<string, string>>;
/** Bank with the filter A1:D5, the payments 10, 20, 40, 80 and `totals`, and Report. */
const list = (totals: Cells, report: Cells) => {
  const rowsOf = (cells: Cells, own: (r: number) => string[]) =>
    [1, 2, 3, 4, 5]
      .map((r) => {
        const formulas = Object.entries(cells).filter(([ref]) => ref.endsWith(String(r)));
        return row(r, [...own(r), ...formulas.map(([ref, f]) => c(ref, 0, { f }))]);
      })
      .join('');
  return mount(
    buildXlsx({
      sheets: [
        {
          name: 'Bank',
          rows: rowsOf(totals, (r) =>
            r === 1
              ? ['Day', 'Payment', 'Amount', 'Total'].map((v, k) => c(`${'ABCD'[k]}1`, v))
              : [c(`A${r}`, r < 4 ? 1 : 2), c(`C${r}`, [10, 20, 40, 80][r - 2]!)]
          ),
          beforeMerges: '<autoFilter ref="A1:D5"/>',
        },
        { name: 'Report', rows: rowsOf(report, () => []) },
      ],
    })
  );
};
const DAY: Cells = { D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' };
const day = () => list(DAY, { B2: 'SUM(Bank!D2:D5)' });
const plain = () => list({}, { B1: 'SUM(Bank!C2:C5)' });

const code = (e: Editor) => e.v.snapshot().refusal?.code;
const steps = (e: Editor) => e.v.snapshot().insertSteps;
/** The sheet, the row and the column of a named cell, for `clear` and `enter`. */
const placeOf = (e: Editor, name: string) => {
  const [sheet, ref] = name.split('!') as [string, string];
  const { row: r, col } = parseCellRef(ref)!;
  return [e.v.snapshot().sheets.findIndex((s) => s.name === sheet), r + 1, col] as const;
};
/** Insert a row above row `r`, and clear each formula that refuses it. The new payment is 1000. */
function insert(e: Editor, r: number): string[] {
  const cleared: string[] = [];
  while (!e.insert(r).ok) {
    const name = e.v.snapshot().refusal!.about!.name!;
    expect(cleared).not.toContain(name);
    cleared.push(name);
    e.clear(...placeOf(e, name));
  }
  e.enter(BANK, r, 2, '1000');
  return cleared.sort();
}
/**
 * Fill each empty cell with the formula of the notice. In the list, only `counted` counts the new
 * row. A cell that adds other emptied cells comes in the next step.
 */
function fill(e: Editor, counted: string) {
  for (let now = steps(e), k = 0; now && k < 2; now = steps(e), k += 1) {
    const { formulas, cellFormulas, cells } = now;
    const text = said(e.v)!;
    for (const cell of cells) {
      const own = cellFormulas ? cellFormulas.find((f) => f.cell === cell)! : formulas!;
      const answer = (cell === counted ? own.opening : (own.closing ?? own.opening))!;
      expect(text).toContain(answer);
      e.enter(...placeOf(e, cell), answer);
    }
  }
  expect(said(e.v)).toBeNull();
}
const total = (e: Editor) => saved(e.v, 'Report', 'B2');

describe('a new payment in a list with a total for each day', () => {
  test.each([
    [2, 'Bank!D4', ['Bank!D3', 'Report!B2']],
    [4, 'Bank!D3', ['Bank!D3', 'Bank!D5']],
    [4, 'Bank!D6', ['Bank!D3', 'Bank!D5']],
  ] as const)('above row %d, counted in %s, is in the total', async (r, counted, cleared) => {
    const e = await day();
    expect(total(e)).toBe(150);
    expect(insert(e, r)).toEqual([...cleared]);
    expect(steps(e)!.formulas).toBeUndefined();
    expect(said(e.v)).toContain('Enter only these formulas, because the row numbers changed.');
    fill(e, counted);
    expect(total(e)).toBe(1150);
  });

  test('has the formulas for both answers, and the text says to count it one time', async () => {
    const e = await day();
    insert(e, 4);
    const own = steps(e)!.cellFormulas!;
    expect([...own].sort((a, b) => a.cell.localeCompare(b.cell))).toEqual([
      { cell: 'Bank!D3', closing: '=SUM(C2:C3)', opening: '=SUM(C2:C4)', group: true },
      { cell: 'Bank!D6', closing: '=SUM(C5:C6)', opening: '=SUM(C4:C6)', group: true },
    ]);
    expect(said(e.v)).toContain('Count row 4 in only one of these totals.');
  });

  test('with a conditional sum for each day', async () => {
    const e = await list(
      { D3: 'SUMIF(A$2:A$3,A3,C$2:C$3)', D5: 'SUMIF(A$4:A$5,A5,C$4:C$5)' },
      { B2: 'SUM(Bank!D2:D5)' }
    );
    insert(e, 4);
    const own = new Map(steps(e)!.cellFormulas!.map((f) => [f.cell, f]));
    expect(own.get('Bank!D3')!.opening).toBe('=SUMIF(A$2:A$4,A3,C$2:C$4)');
    expect(own.get('Bank!D6')!.opening).toBe('=SUMIF(A$4:A$6,A6,C$4:C$6)');
  });

  test('with sums of single cells', async () => {
    const e = await list({ D3: 'C2+C3', D5: 'C4+C5' }, { B2: 'SUM(Bank!D2:D5)' });
    insert(e, 4);
    fill(e, 'Bank!D6');
    expect(total(e)).toBe(1150);
  });

  test('says how the row numbers changed when a formula is too long to show', async () => {
    const long = `SUM(C2:C3)${'+0'.repeat(30)}`;
    const e = await list({ D3: long, D5: 'SUM(C4:C5)' }, { B2: 'SUM(Bank!D2:D5)' });
    insert(e, 4);
    expect(steps(e)!.cellFormulas!.map((f) => f.cell)).toEqual(['Bank!D6']);
    expect(said(e.v)).toContain(
      'Bank!D3: in the noted formula, add 1 to each row number of 4 or higher for sheet Bank.'
    );
  });
});

describe('a new payment at another place than the refused one', () => {
  test('has one formula, which counts it', async () => {
    const e = await plain();
    expect(e.insert(2).ok).toBe(false);
    e.clear(REPORT, 1, 1);
    expect(e.insert(4).ok).toBe(true);
    e.enter(BANK, 4, 2, '1000');
    expect(steps(e)!.cellFormulas).toEqual([{ cell: 'Report!B1', opening: '=SUM(Bank!C2:C6)' }]);
    expect(said(e.v)).toContain('Report!B1: enter =SUM(Bank!C2:C6), which counts row 4.');
    fill(e, 'Report!B1');
    expect(saved(e.v, 'Report', 'B1')).toBe(1150);
  });

  test('keeps its formula right through a move of its cell, a rename and undo', async () => {
    const e = await plain();
    e.insert(2);
    e.clear(REPORT, 1, 1);
    // The cell itself moves to B2, and its formula names the sheet by its new name.
    e.go(REPORT, 1, 0);
    expect(e.v.insertRows().ok).toBe(true);
    expect(e.v.renameSheet(BANK, 'Cash').ok).toBe(true);
    expect(e.insert(4).ok).toBe(true);
    const own = [{ cell: 'Report!B2', opening: '=SUM(Cash!C2:C6)' }];
    expect(steps(e)!.cellFormulas).toEqual(own);
    e.v.undo();
    expect(steps(e)).toMatchObject({ step: 'insert', cells: ['Report!B2'] });
    expect(steps(e)!.cellFormulas).toBeUndefined();
    e.v.redo();
    expect(steps(e)!.cellFormulas).toEqual(own);
    e.enter(BANK, 4, 2, '1000');
    fill(e, 'Report!B2');
    expect(total(e)).toBe(1150);
  });
});

describe('the text before the insert', () => {
  test('says that the noted formula gets new row numbers', async () => {
    const e = await plain();
    expect(e.insert(2).ok).toBe(false);
    expect(strip(e.v).refusal).toContain('Note that formula, clear its cell, and insert again.');
    e.clear(REPORT, 1, 1);
    expect(said(e.v)).toContain('Do not enter the noted formula');
  });
});

describe('a formula that the steps no longer need in its cell', () => {
  test('moves with a cut and a paste, and the steps name the new cell', async () => {
    const e = await plain();
    expect(e.insert(2).ok).toBe(false);
    e.go(REPORT, 1, 1);
    const cut = e.v.cut();
    if (!cut.ok) throw new Error('not cut');
    e.go(REPORT, 9, 1);
    expect(e.v.paste(cut.content).ok).toBe(true);
    // The total is in B9 now, so it is not missing, and it still refuses the row.
    expect(steps(e)).toMatchObject({ step: 'change', cells: ['Report!B9'] });
    expect(e.insert(2).ok).toBe(false);
    expect(code(e)).toBe('filter-range-start');
    expect(insert(e, 2)).toEqual(['Report!B9']);
    fill(e, 'Report!B9');
    expect(saved(e.v, 'Report', 'B9')).toBe(1150);
  });

  test('is of no more use, and a text in its cell ends the wait', async () => {
    const e = await plain();
    insert(e, 2);
    e.v.dismissRowNotice('insertSteps');
    expect(e.insert(3).ok).toBe(false);
    expect(code(e)).toBe('filter-formula-missing');
    expect(strip(e.v).refusal).toContain('If you no longer need it, enter a text.');
    e.enter(REPORT, 1, 1, 'not used');
    expect(e.insert(3).ok).toBe(true);
  });
});

describe('a deleted sheet with the cleared formula', () => {
  for (const name of ['Report', 'Other'])
    for (const isIn of [false, true])
      test(`ends the wait ${isIn ? 'after' : 'before'} the row, also when a new sheet ${name} takes its part`, async () => {
        const e = await plain();
        expect(e.insert(2).ok).toBe(false);
        e.clear(REPORT, 1, 1);
        if (isIn) expect(e.insert(2).ok).toBe(true);
        const step = isIn ? 'fill' : 'insert';
        expect(steps(e)).toMatchObject({ step, cells: ['Report!B1'] });
        expect(e.v.deleteSheet(REPORT).ok).toBe(true);
        expect(steps(e)?.cells ?? []).toEqual([]);
        expect(e.v.addSheet().ok).toBe(true);
        expect(e.v.renameSheet(REPORT, name).ok).toBe(true);
        // B1 of the new sheet never held a formula, so nothing is missing there.
        expect(steps(e)?.cells ?? []).toEqual([]);
        expect(e.insert(3).ok).toBe(true);
        expect(code(e)).toBeUndefined();
        // With the old sheet back, its formula is missing again.
        for (let k = 0; k < 4; k += 1) expect(e.v.undo().ok).toBe(true);
        expect(steps(e)).toMatchObject({ step, cells: ['Report!B1'] });
        if (isIn) {
          expect(e.insert(3).ok).toBe(false);
          expect(code(e)).toBe('filter-formula-missing');
        }
        for (let k = 0; k < 3; k += 1) expect(e.v.redo().ok).toBe(true);
        expect(steps(e)?.cells ?? []).toEqual([]);
        expect(e.insert(3).ok).toBe(true);
      });
});
