// The rows below a worksheet filter that a saved workbook already holds (`filter-row-amounts.ts`).
// A file keeps no notice, so the next amount of the run gives one for all its rows. Only a run of
// entries that starts directly below the list counts (`x:autoFilter/@ref`, `ST_Ref`, ECMA-376
// Part 1, 18.18.62).

import { afterEach, describe, expect, test } from 'bun:test';
import { buildXlsx, c, row } from '../../../../../scripts/fixtures/builder.ts';
import { sheetIndex, workbookIndex, xmlPartOf } from '../../store/index.ts';
import {
  MAX_ENTRY_ROWS,
  entriesBelow,
  joinsEntries,
  type FilterSheet,
} from '../filter-row-amounts.ts';
import { opened, receipt, ManualScheduler } from '../connection/__tests__/harness.ts';
import { connectEditor, type ClientMessage } from '../index.ts';
import {
  BANK,
  book,
  closeEditors,
  mount,
  open,
  packageOf,
  reopen,
  said,
  saved,
  type Editor,
} from './filter-row-editor.ts';

afterEach(closeEditors);

const TOTALS = { B1: 'Bank!D5', B2: 'SUM(Bank!C$1:C$5)' };
const rows = ({ v }: Editor) => {
  v.setActiveSheet(BANK);
  const b = v.snapshot().rowsBelowFilter;
  return b && [b.first, b.last, b.range];
};
type Entry = readonly [row: number, col: number, text: string];

/** The saved list with `cells` below it, in a new editor. */
async function withRows(cells: readonly Entry[]) {
  const first = await open(TOTALS);
  for (const [r, col, text] of cells) first.enter(BANK, r, col, text);
  const e = await reopen(first.v);
  expect(rows(e)).toBeNull();
  return e;
}

describe('a saved workbook with entries below its filter', () => {
  test('gives the notice for the next payment, typed and then pasted', async () => {
    const e = await withRows([[6, 2, '500']]);
    const { v, go, enter } = e;
    enter(BANK, 7, 2, '25');
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
    expect(said(v, 'rowsBelowFilter')).toStartWith('Rows 6 to 7 are outside the filter A1:D5.');
    go(BANK, 8, 0);
    expect(v.paste({ text: '17 Dec\tRent\t30' }).ok).toBe(true);
    expect(rows(e)).toEqual([6, 8, 'A1:D5']);
    // The notice changes no formula: the totals still end at row 5.
    expect(['B1', 'B2'].map((ref) => saved(v, 'Report', ref))).toEqual([150, 150]);
    v.undo();
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
    v.undo();
    expect(rows(e)).toBeNull();
    v.redo();
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
    v.dismissRowNotice('rowsBelowFilter');
    enter(BANK, 7, 2, '26');
    enter(BANK, 6, 2, '501');
    expect(rows(e)).toBeNull();
    v.redo();
    enter(BANK, 8, 2, '31');
    expect(rows(e)).toEqual([6, 8, 'A1:D5']);
  });

  test('gives it for a first paste, also over the saved rows, and for a formula', async () => {
    const saved: readonly Entry[] = [
      [6, 1, 'Fuel'],
      [6, 2, '500'],
      [6, 3, '=SUM(C$1:C6)'],
      [7, 2, '=20+5'],
      [7, 3, '=D6+C7'],
    ];
    for (const [r, text, last] of [
      [8, '30', 8],
      [8, '30\n40', 9],
      [6, '500\n25\n30', 8],
      [5, '80\n500\n25\n30', 8],
      [8, '=15*2', 8],
    ] as const) {
      const e = await withRows(saved);
      e.go(BANK, r, 2);
      expect(e.v.paste({ text }).ok).toBe(true);
      expect([text, rows(e)]).toEqual([text, [6, last, 'A1:D5']]);
    }
  });

  test('stays quiet when the rows between hold no entry of the list', async () => {
    const quiet: readonly (readonly Entry[])[] = [
      // An empty row, a heading and a note.
      [[7, 2, '500']],
      [[6, 2, 'Amount']],
      [[6, 0, 'See the notes']],
      [
        [6, 2, '500'],
        [7, 1, 'Next year'],
      ],
      // The total of the list, with a tax row below it.
      [
        [6, 1, 'Total'],
        [6, 2, '=SUM(C2:C5)'],
      ],
      [
        [6, 2, '=SUM(C2:C5)'],
        [7, 2, '30'],
      ],
      // A number outside the filter, and one in a column with no amounts.
      [[6, 5, '500']],
      [
        [6, 0, 'Room'],
        [6, 1, '12'],
      ],
    ];
    for (const cells of quiet) {
      const e = await withRows(cells);
      e.enter(BANK, 8, 2, '25');
      expect([cells, rows(e)]).toEqual([cells, null]);
      e.go(BANK, 9, 2);
      expect(e.v.paste({ text: '26\n27' }).ok).toBe(true);
      expect([cells, rows(e)]).toEqual([cells, null]);
    }
  });

  test('stays quiet for a correction, a text and another sheet', async () => {
    const e = await withRows([
      [6, 2, '500'],
      [7, 2, '25'],
    ]);
    e.enter(BANK, 6, 2, '450');
    e.enter(BANK, 7, 2, '=20+6');
    e.enter(BANK, 8, 1, 'Fuel');
    e.enter(1, 8, 2, '30');
    expect(rows(e)).toBeNull();
    e.enter(BANK, 8, 2, '30');
    expect(rows(e)).toEqual([6, 8, 'A1:D5']);
  });

  test('takes in the rows after a gap that the user fills', async () => {
    const e = await withRows([[7, 2, '25']]);
    e.enter(BANK, 6, 2, '500');
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
    e.enter(BANK, 8, 2, '30');
    expect(rows(e)).toEqual([6, 8, 'A1:D5']);
  });

  test('keeps the steps of a refused row out of the file, and a cleared balance empty', async () => {
    const first = await open({ B3: 'SUM(Bank!C$1:C3)', A4: 'B3' });
    expect(first.insert(4).ok).toBe(false);
    first.clear(1, 3, 1);
    expect(said(first.v)).toContain('Report!B3');
    const e = await reopen(first.v);
    expect(e.insert(4).ok).toBe(true);
    expect(e.v.snapshot().insertSteps).toBeNull();
    expect(saved(e.v, 'Report', 'A4')).toBe(0);
  });
});

describe('a payment below a row that the user completes last', () => {
  const FILLED = [6, 8, 'A1:D5'];
  /** Row 7 gets its date and its name, and row 8 a complete payment. */
  const pasteBoth = ({ v, go }: Editor) => {
    for (const [r, text] of [
      [7, '17 Dec\tRent'],
      [8, '18 Dec\tFuel\t30'],
    ] as const) {
      go(BANK, r, 0);
      expect(v.paste({ text }).ok).toBe(true);
    }
  };

  test('is in the notice, with undo and redo', async () => {
    const e = await open(TOTALS);
    const { v, enter } = e;
    enter(BANK, 6, 2, '500');
    pasteBoth(e);
    expect(rows(e)).toEqual([6, 6, 'A1:D5']);
    enter(BANK, 7, 2, '25');
    expect(rows(e)).toEqual(FILLED);
    expect(said(v, 'rowsBelowFilter')).toBe(
      'Rows 6 to 8 are outside the filter A1:D5. Totals and links that end at row 5 leave them out. If a record is already in the list, clear it in rows 6 to 8. If not, insert a row above row 5, enter the record and any balance there, then clear it in rows 6 to 8.'
    );
    expect(['B1', 'B2'].map((ref) => saved(v, 'Report', ref))).toEqual([150, 150]);
    for (let k = 0; k < 2; k += 1) {
      v.undo();
      expect(rows(e)).toEqual([6, 6, 'A1:D5']);
      v.redo();
      expect(rows(e)).toEqual(FILLED);
    }
    // The next payment goes on from the last row.
    enter(BANK, 9, 2, '35');
    expect(rows(e)).toEqual([6, 9, 'A1:D5']);
  });

  test('counts once in the totals when the user follows the notice', async () => {
    const first = await open(TOTALS);
    first.enter(BANK, 6, 2, '500');
    pasteBoth(first);
    const e = await reopen(first.v);
    e.enter(BANK, 7, 2, '25');
    for (const amount of ['500', '25', '30']) {
      expect(e.insert(5).ok).toBe(true);
      e.enter(BANK, 5, 2, amount);
    }
    expect(rows(e)).toEqual([9, 11, 'A1:D8']);
    for (const r of [9, 10, 11]) {
      e.go(BANK, r, 0);
      expect(rows(e)).toEqual([9, 11, 'A1:D8']);
      for (const col of [0, 1, 2]) e.clear(BANK, r, col);
    }
    expect(rows(e)).toBeNull();
    expect(['B1', 'B2'].map((ref) => saved(e.v, 'Report', ref))).toEqual([705, 705]);
  });

  test('is in the notice after a save, with undo and redo', async () => {
    const first = await open(TOTALS);
    first.enter(BANK, 6, 2, '500');
    pasteBoth(first);
    const e = await reopen(first.v);
    expect(rows(e)).toBeNull();
    e.enter(BANK, 7, 2, '25');
    expect(rows(e)).toEqual(FILLED);
    e.v.undo();
    expect(rows(e)).toBeNull();
    e.v.redo();
    expect(rows(e)).toEqual(FILLED);
    const again = await reopen(e.v);
    expect(rows(again)).toBeNull();
    again.enter(BANK, 9, 2, '35');
    expect(rows(again)).toEqual([6, 9, 'A1:D5']);
  });

  test('is in it after one paste with an empty amount, and after an empty row', async () => {
    for (const text of [
      '16 Dec\tInvoice\t500\n17 Dec\tRent\t\n18 Dec\tFuel\t30',
      '16 Dec\tInvoice\t500\n\t\t\n18 Dec\tFuel\t30',
    ])
      for (const saves of [false, true]) {
        let e = await open(TOTALS);
        e.go(BANK, 6, 0);
        expect(e.v.paste({ text }).ok).toBe(true);
        expect(rows(e)).toEqual([6, 6, 'A1:D5']);
        if (saves) e = await reopen(e.v);
        e.enter(BANK, 7, 2, '=20+5');
        expect(rows(e)).toEqual(FILLED);
      }
  });

  test('is in it when the first amount came with an insert, a close or a date', async () => {
    // The new empty row 6 moves the saved payment to row 7.
    const e = await withRows([[6, 2, '500']]);
    expect(e.insert(6).ok).toBe(true);
    expect(rows(e)).toEqual([6, 6, 'A1:D5']);
    e.enter(BANK, 6, 2, '25');
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);

    const closed = await open(TOTALS);
    closed.enter(BANK, 6, 2, '500');
    pasteBoth(closed);
    closed.v.dismissRowNotice('rowsBelowFilter');
    closed.enter(BANK, 7, 2, '25');
    expect(rows(closed)).toEqual(FILLED);

    // A date is a number, so it gives the notice of its row before the amount does.
    const dated = await withRows([[8, 2, '30']]);
    dated.enter(BANK, 6, 2, '500');
    dated.enter(BANK, 7, 0, '46000');
    dated.enter(BANK, 7, 2, '25');
    expect(rows(dated)).toEqual(FILLED);
    // Also when the user closed the notice of the date. A correction is no news after a close.
    dated.v.undo();
    dated.v.dismissRowNotice('rowsBelowFilter');
    dated.enter(BANK, 7, 2, '25');
    expect(rows(dated)).toEqual(FILLED);
    dated.v.dismissRowNotice('rowsBelowFilter');
    dated.enter(BANK, 7, 2, '26');
    dated.enter(BANK, 8, 2, '31');
    expect(rows(dated)).toBeNull();
  });

  test('is in it when the row between them goes away', async () => {
    const e = await withRows([[8, 2, '30']]);
    e.enter(BANK, 6, 2, '500');
    expect(rows(e)).toEqual([6, 6, 'A1:D5']);
    e.go(BANK, 7, 0);
    expect(e.v.deleteRows().ok).toBe(true);
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
    e.v.undo();
    expect(rows(e)).toEqual([6, 6, 'A1:D5']);
  });

  test('ends at an empty row, a note, a total and another column', async () => {
    const ends: readonly (readonly Entry[])[] = [
      [],
      [[9, 1, 'Next year']],
      [
        [9, 1, 'Total'],
        [9, 2, '=SUM(C2:C5)'],
      ],
      [[9, 3, '=D5']],
      [[9, 1, '12']],
      [[9, 5, '40']],
    ];
    for (const cells of ends) {
      const e = await withRows([[6, 2, '500'], [8, 2, '30'], ...cells, [10, 2, '40']]);
      e.enter(BANK, 7, 2, '25');
      expect([cells, rows(e)]).toEqual([cells, FILLED]);
    }
  });

  test('reads the workbook after a paste that also changes the rows below', async () => {
    const e = await withRows([
      [6, 2, '500'],
      [8, 2, '30'],
      [9, 2, '40'],
    ]);
    e.go(BANK, 7, 2);
    expect(e.v.paste({ text: '25\nn/a' }).ok).toBe(true);
    expect(rows(e)).toEqual([6, 7, 'A1:D5']);
  });
});

test('a connected editor gives the notice with the receipt of the entry, and of the paste', async () => {
  const first = await open(TOTALS);
  first.enter(BANK, 6, 2, '500');
  const e = await reopen(first.v);
  const sent: ClientMessage[] = [];
  const r = connectEditor(e.v, {
    transport: { send: (m) => void sent.push(m) },
    scheduler: new ManualScheduler(),
  });
  if (!r.ok) throw new Error(r.code);
  r.connection.receive(opened(1));
  const land = () => {
    const last = sent.filter((m) => m.kind === 'command').at(-1);
    if (last?.kind !== 'command') throw new Error('no command');
    r.connection.receive(receipt(last.requestId, last.baseRevision));
  };
  e.enter(BANK, 7, 2, '25');
  expect(rows(e)).toBeNull();
  land();
  expect(rows(e)).toEqual([6, 7, 'A1:D5']);
  e.go(BANK, 8, 2);
  expect(e.v.paste({ text: '30\n35' }).ok).toBe(true);
  expect(rows(e)).toEqual([6, 7, 'A1:D5']);
  land();
  expect(rows(e)).toEqual([6, 9, 'A1:D5']);
  // A gap in row 10 keeps the payment in row 11 out until its receipt applies.
  e.enter(BANK, 11, 2, '40');
  land();
  expect(rows(e)).toEqual([6, 9, 'A1:D5']);
  e.enter(BANK, 10, 2, '38');
  expect(rows(e)).toEqual([6, 9, 'A1:D5']);
  land();
  expect(rows(e)).toEqual([6, 11, 'A1:D5']);
});

describe('the first amount of a row whose notice was closed', () => {
  test('gives the notice again, for an inserted empty row and after a name', async () => {
    for (const cells of [
      [[7, 2, '25']],
      [
        [7, 1, 'Fuel'],
        [7, 2, '25'],
      ],
      [[7, 2, '=20+5']],
    ] as const) {
      const e = await open(TOTALS);
      const { v, insert, enter } = e;
      enter(BANK, 9, 2, '1');
      enter(BANK, 6, 2, '500');
      expect(insert(7).ok).toBe(true);
      expect(rows(e)).toEqual([6, 7, 'A1:D5']);
      v.dismissRowNotice('rowsBelowFilter');
      expect(rows(e)).toBeNull();
      for (const [r, col, text] of cells) enter(BANK, r, col, text);
      expect(rows(e)).toEqual([6, 7, 'A1:D5']);
      v.undo();
      expect(rows(e)).toBeNull();
      v.redo();
      expect(rows(e)).toEqual([6, 7, 'A1:D5']);
      // The next amount of the row is no news after another close.
      v.dismissRowNotice('rowsBelowFilter');
      enter(BANK, 7, 3, '=SUM(C$1:C7)');
      enter(BANK, 7, 2, '26');
      enter(BANK, 6, 3, '650');
      expect(rows(e)).toBeNull();
    }
  });
});

describe('the run of entries', () => {
  const sheetOf = (count: number, gap = 0): FilterSheet => {
    const body = Array.from({ length: count + 5 }, (_, k) => k + 2).flatMap((r) =>
      r === gap ? [] : [row(r, [c(`C${r}`, r)])]
    );
    const pkg = packageOf(
      buildXlsx({
        sheets: [
          {
            name: 'Bank',
            rows: row(1, [c('C1', 'Amount')]) + body.join(''),
            beforeMerges: '<autoFilter ref="A1:D5"/>',
          },
        ],
      })
    );
    const part = xmlPartOf(pkg, workbookIndex(pkg)!.sheets[0]!.partName!)!;
    return { pkg, part, name: 'Bank', range: [0, 0, 4, 3], amounts: new Map() };
  };

  test('is read once for a change, up to a limit, and never past its end', () => {
    const at = 5 + MAX_ENTRY_ROWS;
    expect(joinsEntries(sheetOf(at), 5, at)).toBe(true);
    expect(joinsEntries(sheetOf(at), 5, at + 1)).toBe(false);
    const sheet = sheetOf(200, 100);
    const { cells } = sheetIndex(sheet.part);
    expect(cells.size).toBeGreaterThan(200);
    expect(joinsEntries(sheet, 5, 200)).toBe(false);
    expect(sheet.runEnd).toBe(99);
    // The same change asks again for the next row, and for a row above the end of the run.
    const { runEnd: _, ...rest } = sheet;
    let reads = 0;
    const counted = Object.defineProperty({ ...rest, runEnd: 99 }, 'part', {
      get: () => ((reads += 1), sheet.part),
    }) as FilterSheet;
    expect(joinsEntries(counted, 5, 201)).toBe(false);
    expect(reads).toBeLessThanOrEqual(1);
    expect(joinsEntries(sheet, 5, 99)).toBe(true);
    // An empty row directly above costs one lookup, however far down the amount is.
    expect(joinsEntries(sheetOf(1), 5, 900)).toBe(false);
  });

  test('goes on below a row up to the same limit, and only from an entry', () => {
    expect(entriesBelow(sheetOf(3), 5)).toBe(3);
    expect(entriesBelow(sheetOf(3), 8)).toBe(0);
    expect(entriesBelow(sheetOf(MAX_ENTRY_ROWS - 1), 5)).toBe(MAX_ENTRY_ROWS - 1);
    expect(entriesBelow(sheetOf(3 * MAX_ENTRY_ROWS), 5)).toBe(MAX_ENTRY_ROWS);
    // Row 6 is empty, so the entries after it are other content.
    expect(entriesBelow(sheetOf(20, 6), 5)).toBe(0);
    expect(entriesBelow(sheetOf(20, 12), 5)).toBe(5);
  });

  test('says when the limit stopped it, and names the rest with a later change', async () => {
    const last = 7 + MAX_ENTRY_ROWS;
    // One entry fits in the last row that the limit allows, and two do not.
    for (const [end, more] of [
      [last - 1, false],
      [last + 1, true],
    ] as const) {
      const first = await open(TOTALS);
      first.go(BANK, 8, 2);
      const text = Array.from({ length: end - 7 }, () => '1').join('\n');
      expect(first.v.paste({ text }).ok).toBe(true);
      const e = await reopen(first.v);
      e.enter(BANK, 6, 2, '500');
      expect(rows(e)).toEqual([6, 6, 'A1:D5']);
      e.enter(BANK, 7, 2, '25');
      const named = more ? last : end;
      expect(rows(e)).toEqual([6, named, 'A1:D5']);
      expect(e.v.snapshot().rowsBelowFilter!.more).toBe(more ? true : undefined);
      const rest = `The editor checked no rows below row ${last}. Look there for more entries.`;
      expect(said(e.v, 'rowsBelowFilter')!.endsWith(rest)).toBe(more);
      e.v.undo();
      e.v.redo();
      expect(e.v.snapshot().rowsBelowFilter!.more).toBe(more ? true : undefined);
      e.enter(BANK, end + 1, 2, '30');
      expect(rows(e)).toEqual([6, end + 1, 'A1:D5']);
      expect(e.v.snapshot().rowsBelowFilter!.more).toBeUndefined();
    }
  });
});

test('the generated list has no row below its filter', async () => {
  expect(rows(await mount(book(TOTALS)))).toBeNull();
});
