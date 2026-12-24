// The count of a new row through the commands of a real editor (`route.ts`): insert and delete a
// row, clear a cell, enter a day, an amount and a formula, and the snapshot that each one publishes.
// Each flow does what the notices say, and ends with what they then say.

import { countBook, DAYS, type CountBook } from './count-book.ts';
import { COUNT_SITES } from './count-sites.ts';
import { runFlows, type Editor, type Flow, type RouteResult } from './route.ts';
import { toldCount, type ToldCount } from './run.ts';

interface Hand {
  /** `Bank` and then the row, from 1. */
  readonly insert: (row: number) => boolean;
  readonly remove: (row: number) => boolean;
  /** A cell such as `Report!B2`. */
  readonly clear: (cell: string) => boolean;
  /** The cells from one to another one of the same sheet. */
  readonly clearRange: (from: string, to: string) => boolean;
  readonly enter: (cell: string, text: string) => boolean;
}

export function handOf(editor: Editor): Hand {
  const placeOf = (ref: string) => ({
    row: Number(ref.slice(1)) - 1,
    col: 'ABCD'.indexOf(ref[0]!),
  });
  const go = (cell: string) => {
    const [sheet, ref] = cell.split('!') as [string, string];
    editor.setActiveSheet(sheet === 'Bank' ? 0 : 1);
    editor.select(placeOf(ref));
  };
  return {
    insert: (row) => {
      go(`Bank!A${row}`);
      return editor.insertRows().ok;
    },
    remove: (row) => {
      go(`Bank!A${row}`);
      return editor.deleteRows().ok;
    },
    clear: (cell) => {
      go(cell);
      return editor.clearValues().ok;
    },
    clearRange: (from, to) => {
      go(from);
      editor.select(placeOf(from.split('!')[1]!), placeOf(to.split('!')[1]!));
      return editor.clearValues().ok;
    },
    enter: (cell, text) => {
      go(cell);
      return editor.enterValue(text).ok;
    },
  };
}

const [DAY_ONE, DAY_TWO] = DAYS;
const RANGES = { D3: 'SUM(C2:C3)', D5: 'SUM(C4:C5)' };
const KEYED = { D3: 'SUMIF(A:A,A3,C:C)', D5: 'SUMIF(A:A,A5,C:C)' };
const QUIET: ToldCount = { steps: null, below: null };
const yes = (n: number) => Array.from({ length: n }, () => true);

interface Plan {
  readonly book: Omit<CountBook, 'last'>;
  readonly go: (hand: Hand) => readonly boolean[];
  readonly accepted: readonly boolean[];
  readonly told: ToldCount;
}

export const COUNT_FLOWS: readonly Plan[] = [
  {
    // A new day: its own total first, and then the formula of the report. The next edit of the row
    // keeps the notice quiet, until its day becomes one that has a total.
    book: { totals: KEYED, report: { B2: 'SUM(Bank!D2:D5)' } },
    go: ({ insert, clear, enter }) => [
      insert(2),
      clear('Report!B2'),
      insert(2),
      enter('Bank!A2', "'2026-11-30"),
      enter('Bank!C2', '1000'),
      enter('Bank!D2', '=SUMIF(A:A,A2,C:C)'),
      enter('Report!B2', '=SUM(Bank!D2:D6)'),
      enter('Bank!B2', 'Rent'),
      enter('Bank!A2', `'${DAY_ONE}`),
    ],
    accepted: [false, ...yes(8)],
    told: {
      steps: {
        step: 'check',
        row: 2,
        cells: 'Report!B2',
        totals: 'twice Bank!D2 Bank!D2 Bank!D4',
      },
      below: null,
    },
  },
  {
    // The user leaves the row out of the report.
    book: { totals: KEYED, report: { B2: 'SUM(Bank!D2:D5)' } },
    go: ({ insert, clear, enter }) => [
      insert(2),
      clear('Report!B2'),
      insert(2),
      enter('Bank!A2', "'2026-11-30"),
      enter('Bank!C2', '1000'),
      enter('Report!B2', '=SUM(Bank!D3:D6)'),
    ],
    accepted: [false, ...yes(5)],
    told: QUIET,
  },
  {
    // The totals of two days, cleared one after the other, and a yes for both.
    book: { totals: RANGES, report: { B2: 'SUM(Bank!D:D)' } },
    go: ({ insert, clear, enter }) => [
      insert(4),
      clear('Bank!D3'),
      insert(4),
      clear('Bank!D5'),
      insert(4),
      enter('Bank!A4', `'${DAY_TWO}`),
      enter('Bank!C4', '1000'),
      enter('Bank!D3', '=SUM(C2:C4)'),
      enter('Bank!D6', '=SUM(C4:C6)'),
    ],
    accepted: [false, true, false, ...yes(6)],
    told: {
      steps: {
        step: 'check',
        row: 4,
        cells: 'Report!B2',
        totals: 'twice Bank!D4 Bank!D3 Bank!D6',
        enter: ['Bank!D3 closing =SUM(C2:C3)', 'Bank!D6 closing =SUM(C5:C6)'],
      },
      below: null,
    },
  },
  {
    // Each record has its own value in D, and the new one has none yet.
    book: { totals: { D3: 'C3*0.2', D5: 'C5*0.2' }, report: { B2: 'SUM(Bank!D2:D5)' } },
    go: ({ insert, clear, enter }) => [
      insert(2),
      clear('Report!B2'),
      insert(2),
      enter('Report!B2', '=SUM(Bank!D2:D6)'),
      enter('Bank!C2', '1000'),
    ],
    accepted: [false, ...yes(4)],
    told: {
      steps: { step: 'check', row: 2, cells: 'Report!B2', totals: 'missing Bank!D2 =C2*0.2' },
      below: null,
    },
  },
  {
    // A record with only a name in D is no total. A count beside it refuses the row, and the
    // notice gives its text again. The check then reads the names near the row. That text does not
    // count the new row, so a warning stays.
    book: {
      totals: { ...KEYED, D2: 'Rate', D3: 'Rate*COUNT(C2:C3)' },
      report: { B2: 'SUM(Bank!D:D)' },
      rate: 'Report!$B$9',
    },
    go: ({ insert, clear, enter }) => [
      insert(4),
      clear('Bank!D3'),
      insert(4),
      enter('Bank!D3', '=Rate*COUNT(C2:C3)'),
      enter('Bank!A4', `'${DAY_TWO}`),
      enter('Bank!C4', '1000'),
    ],
    accepted: [false, ...yes(5)],
    told: { steps: { step: 'check', row: 4, cells: 'Bank!D3' }, below: null },
  },
  {
    // A total that the editor cannot follow. No cell is cleared, and no row goes in.
    book: { totals: { ...KEYED, D3: 'SUBTOTAL(9,C2:C3)' }, report: { B2: 'SUM(Bank!D2:D5)' } },
    go: ({ insert }) => [insert(4)],
    accepted: [false],
    told: {
      steps: {
        step: 'change',
        row: 4,
        cells: 'Bank!D3',
        refusal: 'filter-range-end',
        unchangeable: 'unclear-total',
      },
      below: null,
    },
  },
  {
    // The record with the total of its day. The total goes to the record above, and then it leaves.
    book: { totals: KEYED, report: { B2: 'SUM(Bank!D2:D5)' } },
    go: ({ remove, clear, enter }) => [
      remove(3),
      enter('Bank!D2', '=SUMIF(A:A,A2,C:C)'),
      clear('Bank!D3'),
      remove(3),
    ],
    accepted: [false, true, true, true],
    told: QUIET,
  },
];

export const runCountRoute = (): Promise<RouteResult> =>
  runFlows(
    COUNT_FLOWS.map(({ book, go, ...f }): Flow<ToldCount> => ({
      ...f,
      bytes: countBook({ ...book, last: 5 }),
      go: (editor) => go(handOf(editor)),
    })),
    { sites: COUNT_SITES, told: toldCount }
  );
