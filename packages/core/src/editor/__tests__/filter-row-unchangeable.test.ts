// A refused record of a worksheet filter (`x:autoFilter`, `CT_AutoFilter`, ECMA-376 Part 1, 18.3.1.2)
// names a formula to clear and enter again. The user cannot do that with a locked cell
// (`x:protection/@locked`, 18.8.33), a hidden cell, a cell of a hidden sheet (`x:sheet/@state`,
// 18.2.19), or a defined name (18.2.5). The message then gives the reason and no such step.
// `filter-row-target.test.ts` has the merged cells and the values of the new row.

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import type { EditRefusal } from '../index.ts';
import { unchangeableOf } from '../filter-row-guide.ts';
import {
  BANK,
  REPORT,
  closeEditors,
  mount,
  packageOf,
  reopen,
  said,
  strip,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

interface Report {
  /** The formulas of Report, one in each row. */
  readonly cells?: Readonly<Record<string, string>>;
  /** The cells with a cell format that is not locked. */
  readonly unlocked?: readonly string[];
  readonly isProtected?: boolean;
  readonly state?: 'hidden' | 'veryHidden';
  readonly cols?: string;
  readonly rowAttrs?: string;
  readonly names?: string;
  /** The rows of Bank that are hidden. */
  readonly hidden?: readonly number[];
}
/** Bank with the filter A1:D5, the amounts in C and the balance in D, and Report. */
const book = ({ cells = {}, unlocked = [], hidden = [], names, ...report }: Report) =>
  buildXlsx({
    ...(names && { definedNames: names }),
    styles: {
      cellXfs: [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1"><protection locked="0"/></xf>',
      ],
    },
    sheets: [
      {
        name: 'Bank',
        rows:
          row(1, [c('A1', 'Date'), c('B1', 'Payment'), c('C1', 'Amount'), c('D1', 'Balance')]) +
          [2, 3, 4, 5]
            .map((r) =>
              row(
                r,
                [c(`C${r}`, r * 10), c(`D${r}`, 0, { f: `SUM(C$1:C${r})` })],
                hidden.includes(r) ? 'hidden="1"' : ''
              )
            )
            .join(''),
        beforeMerges: '<autoFilter ref="A1:D5"/>',
      },
      {
        name: 'Report',
        rows: Object.entries(cells)
          .map(([ref, f]) =>
            row(
              Number(ref.slice(1)),
              [
                f.startsWith('<f')
                  ? `<c r="${ref}">${f}<v>0</v></c>`
                  : c(ref, 0, { f, ...(unlocked.includes(ref) && { s: 1 }) }),
              ],
              report.rowAttrs ?? ''
            )
          )
          .join(''),
        ...(report.state && { state: report.state }),
        ...(report.cols && { cols: report.cols }),
        ...(report.isProtected && { beforeMerges: '<sheetProtection sheet="1"/>' }),
      },
    ],
  });

const REASONS = {
  locked:
    'That cell is locked on a protected sheet. Remove the sheet protection in another application, then try again.',
  'hidden-cell':
    'That cell is in a hidden row or column. Show it in another application, then try again.',
  'hidden-sheet':
    'That cell is on a hidden sheet. Show the sheet in another application, then try again.',
  'defined-name':
    'The editor cannot change a defined name. Change it in another application, then try again.',
  formula:
    'The editor cannot clear that cell. Change its formula in another application, then try again.',
  'merged-cell': 'Merged cells cover that cell. Unmerge them, then try again.',
  'hidden-target':
    'The new row also needs a value in Bank!D4, which is in a hidden column. Show that column in another application, then try again.',
  'merged-target':
    'The new row also needs a value in Bank!D4, which merged cells would cover. Unmerge them, then try again.',
  'unclear-total':
    'The editor cannot check which rows Bank!D3 counts. Nothing changed. Ask the person who maintains this workbook to add the row.',
} as const satisfies Record<NonNullable<EditRefusal['unchangeable']>, string>;

/** A closing balance of row 3 on Report. */
const TOTAL = 'SUM(Bank!C$1:C3)';
const restore = (cells: string, reason?: string) =>
  `Finish before saving. A blank cell can count as 0. ${reason ? reason + ' ' : ''}The row cannot go in yet, so put back the formula in ${cells}. Undo the clear, or enter the formula again. A saved file does not keep these steps.`;
const shown = (e: Editor) => e.v.snapshot().insertSteps;

describe('a refused record whose formula the user cannot change', () => {
  const cells = { B3: TOTAL };
  const NAME = '<definedName name="Paid">SUM(Bank!$C$2:$C$3)</definedName>';
  const COLS = '<cols><col min="2" max="2" width="10" hidden="1"/></cols>';
  // `x:f/@t` `array` (`ST_CellFormulaType`, 18.18.6): the editor clears no such cell.
  const ARRAY = '<f t="array" ref="B3">SUM(Bank!C$1:C3)</f>';
  const books: Readonly<Record<string, readonly [Report, keyof typeof REASONS, string]>> = {
    'a locked total': [{ cells, isProtected: true }, 'locked', 'the formula in Report!B3'],
    'a locked link': [
      { cells: { B3: 'Bank!D3' }, isProtected: true },
      'locked',
      'the opening or closing balance in Report!B3',
    ],
    'a locked sum of single cells': [
      { cells: { B3: 'Bank!C2+Bank!C3+Bank!C4+Bank!C5' }, isProtected: true },
      'locked',
      'the formula in Report!B3',
    ],
    'a cell in a hidden row': [
      { cells, rowAttrs: 'hidden="1"' },
      'hidden-cell',
      'the formula in Report!B3',
    ],
    'a cell in a hidden column': [{ cells, cols: COLS }, 'hidden-cell', 'the formula in Report!B3'],
    'a hidden sheet': [{ cells, state: 'hidden' }, 'hidden-sheet', 'the formula in Report!B3'],
    'a hidden sheet that only a program shows': [
      { cells, state: 'veryHidden' },
      'hidden-sheet',
      'the formula in Report!B3',
    ],
    'an array formula': [{ cells: { B3: ARRAY } }, 'formula', 'the formula in Report!B3'],
    'a defined name': [{ names: NAME }, 'defined-name', 'the defined name Paid'],
  };
  for (const [name, [report, why, subject]] of Object.entries(books))
    test(`gives the reason and no step for it: ${name}`, async () => {
      const e = await mount(book(report));
      const text = `No row was inserted: ${subject} can leave out the new row. ${REASONS[why]}`;
      /** The refusal, and the same text in the notice that stays after the next selection. */
      const refuses = (v: Editor) => {
        expect(v.insert(4).ok).toBe(false);
        expect(v.v.snapshot().refusal?.unchangeable).toBe(why);
        expect([strip(v.v).refusal, said(v.v)]).toEqual([text, null]);
        v.go(BANK, 2, 0);
        expect([strip(v.v).refusal, said(v.v)]).toEqual([
          null,
          why === 'defined-name' ? null : text,
        ]);
      };
      refuses(e);
      // The reason is right: the clear of the message would be refused.
      if (why === 'locked' || why === 'hidden-cell' || why === 'formula') {
        e.go(REPORT, 3, 1);
        expect(e.v.clearValues().ok).toBe(false);
      } else if (why === 'hidden-sheet') {
        e.v.setActiveSheet(REPORT);
        expect(e.v.snapshot().activeSheet).toBe(BANK);
      }
      refuses(await reopen(e.v));
      // An edit, its undo, and its redo keep the reason.
      e.enter(BANK, 9, 5, 'note');
      expect(e.v.undo().ok).toBe(true);
      refuses(e);
      expect(e.v.redo().ok).toBe(true);
      refuses(e);
    });

  test('keeps the steps for a cell that is not locked on a protected sheet', async () => {
    const e = await mount(book({ cells, unlocked: ['B3'], isProtected: true }));
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal).not.toHaveProperty('unchangeable');
    expect(strip(e.v).refusal).toContain('Note that formula, clear its cell, and insert again.');
    e.clear(REPORT, 3, 1);
    expect(e.insert(4).ok).toBe(true);
    e.enter(REPORT, 3, 1, `=${TOTAL}`);
    expect(said(e.v)).toBeNull();
  });

  test('says why a deleted record is refused', async () => {
    const e = await mount(book({ cells: { B3: 'Bank!C3*2' }, isProtected: true }));
    e.go(BANK, 3, 0);
    expect(e.v.deleteRows().ok).toBe(false);
    expect(strip(e.v).refusal).toBe(
      `Nothing was deleted: the formula in Report!B3 refers directly to this record. ${REASONS.locked}`
    );
  });

  test('says that the formula must change first when the filter hides each record', async () => {
    // A total less the later records, down to the row below the list. Only one range takes that row.
    const cells = Object.fromEntries(
      [2, 3, 4, 5].map((r) => [`B${r}`, `SUM(Bank!C$1:C$5)-SUM(Bank!C${r + 1}:C$6)`])
    );
    const e = await mount(book({ cells, isProtected: true, hidden: [2, 3, 4, 5] }));
    expect(e.insert(6).ok).toBe(false);
    expect(e.v.snapshot().refusal?.belowFilter).toBe(true);
    expect(strip(e.v).refusal).toEndWith(
      `insert a row above the last record that the grid shows. If the grid shows no record, that formula must change first. ${REASONS.locked}`
    );
  });

  test('finds the reason once for each revision', () => {
    const pkg = packageOf(book({ cells, isProtected: true }));
    const about = { kind: 'cell', name: 'Report!B3' } as const;
    expect(unchangeableOf(pkg, about)).toBe('locked');
    let reads = 0;
    const parts = pkg.parts;
    Object.defineProperty(pkg, 'parts', { get: () => ((reads += 1), parts) });
    expect(unchangeableOf(pkg, about)).toBe('locked');
    expect(reads).toBe(0);
  });
});

describe('a cell that is cleared before the row meets one that cannot change', () => {
  const locked: Report = {
    cells: { B3: TOTAL, A4: TOTAL },
    unlocked: ['B3'],
    isProtected: true,
  };
  const LOCKED = `No row was inserted: the formula in Report!A4 can leave out the new row. ${REASONS.locked}`;

  /** The first refusal, its clear, and the second refusal. */
  const stuck = async (report: Report) => {
    const e = await mount(book(report));
    expect(e.insert(4).ok).toBe(false);
    e.clear(REPORT, 3, 1);
    expect(shown(e)?.step).toBe('insert');
    expect(e.insert(4).ok).toBe(false);
    return e;
  };

  test('asks for its formula again, beside the refusal and after it', async () => {
    const e = await stuck(locked);
    expect([strip(e.v).refusal, said(e.v)]).toEqual([LOCKED, restore('Report!B3')]);
    e.go(REPORT, 4, 0);
    expect([strip(e.v).refusal, said(e.v)]).toEqual([null, restore('Report!B3', LOCKED)]);
    const steps = shown(e);
    expect(steps).toMatchObject({ step: 'change', cells: ['Report!A4'], restore: ['Report!B3'] });
    // An equal notice keeps its object.
    e.go(REPORT, 1, 0);
    expect(shown(e)).toBe(steps);
  });

  test('an undo of the clear ends the steps, and the total is as before', async () => {
    const e = await stuck(locked);
    expect(e.v.undo().ok).toBe(true);
    expect(said(e.v)).toBeNull();
    expect(e.insert(4).ok).toBe(false);
    expect(e.v.snapshot().refusal?.about?.name).toBe('Report!B3');
    expect(strip(e.v).refusal).toContain('Note that formula, clear its cell, and insert again.');
    expect(e.v.redo().ok).toBe(true);
    expect(e.insert(4).ok).toBe(false);
    expect([strip(e.v).refusal, said(e.v)]).toEqual([LOCKED, restore('Report!B3')]);
  });

  test('a formula that is entered again leaves only the reason, until a close', async () => {
    const e = await stuck(locked);
    e.enter(REPORT, 3, 1, `=${TOTAL}`);
    expect(said(e.v)).toBe(LOCKED);
    expect(shown(e)).not.toHaveProperty('restore');
    e.v.dismissRowNotice('insertSteps');
    expect(said(e.v)).toBeNull();
  });

  test('a saved workbook gives the reason and no cell to put back', async () => {
    const e = await reopen((await stuck(locked)).v);
    expect(e.insert(4).ok).toBe(false);
    expect([strip(e.v).refusal, said(e.v)]).toEqual([LOCKED, null]);
  });

  test('a defined name that refuses the row next does the same', async () => {
    const e = await stuck({
      cells: { B3: TOTAL },
      names: '<definedName name="Paid">SUM(Bank!$C$2:$C$3)</definedName>',
    });
    const text = `No row was inserted: the defined name Paid can leave out the new row. ${REASONS['defined-name']}`;
    expect([strip(e.v).refusal, said(e.v)]).toEqual([text, restore('Report!B3')]);
    e.go(REPORT, 1, 0);
    expect(said(e.v)).toBe(restore('Report!B3', text));
    expect(shown(e)).toMatchObject({ step: 'change', cells: [], restore: ['Report!B3'] });
    // An edit that moves no name keeps the reason. The undo of the clear ends the steps.
    e.enter(REPORT, 9, 0, 'note');
    expect(said(e.v)).toBe(restore('Report!B3', text));
    expect(e.v.undo().ok).toBe(true);
    expect(said(e.v)).toBe(restore('Report!B3', text));
    expect(e.v.undo().ok).toBe(true);
    expect(said(e.v)).toBeNull();
  });
});
