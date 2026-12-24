// The cases for the count of a new row (`count-sites.ts`). Each one opens a list with a total for
// each day (`count-book.ts`) in a real store, does what a user does, and measures the last call of a
// host (`run.ts`): the guide of a refused row edit, the follow of a change, or the snapshot.
//
// The expected reads come from the source, in the order of its calls. They are written out here and
// in `count-reads.ts`, never taken from a run. Each case runs with 4 records and with 500. Only the
// walks over one column and over the cells of a sheet grow, and each one runs once for a revision.
//
// The sums are `SUM` (ECMA-376 Part 1, 18.17.7.306) and `SUMIF` (18.17.7.307).

import { amount, clear, formula, insert, put, remove } from './case-parts.ts';
import type { Cells } from './book.ts';
import type { Result } from './cases.ts';
import { countBook, DAYS, type CountBook } from './count-book.ts';
import {
  amountIn,
  answer,
  asked,
  count,
  filled,
  isRead,
  KEY_TEXT,
  keyText,
  LEFT,
  LIST,
  moves,
  NAMED_COLUMN,
  NAMED_TEXT,
  NAMED_TOTAL,
  near,
  NEXT,
  NOTED,
  oldText,
  otherAmount,
  readTotals,
  RECORD_TEXT,
  REPORT_TEXT,
  SETTLED,
  text,
  totals,
  type Rows,
} from './count-reads.ts';
import { COUNT_SITES } from './count-sites.ts';
import { built } from './expected-reads.ts';
import { run, toldCount, type Kind, type Lens, type Step, type ToldCount } from './run.ts';
import type { Read } from './trace.ts';

/** The last record row of the small and of the large workbook. */
const SIZES = [5, 501] as const;

/** The indexed cells: a header, a day and an amount for each record, and `more`. */
const bankCells = (last: number, more: number) => 4 + 2 * (last - 1) + more;
const reportCells = (last: number, more: number) => last - 1 + more;

const typed = (ref: string, value: string) => put('Bank', ref, { type: 'string', value });
const report = (ref: string, value: string) => put('Report', ref, { type: 'formula', text: value });
/** The day and the amount of the new record in the row `r`. */
const pay = (r: number, day: string): readonly Step[] => [[typed(`A${r}`, day)], [amount(`C${r}`)]];
const NEW_DAY = '2026-11-30';

/** A range for each day, and a conditional sum with the key of each day. */
const ranges = (last: number): Cells => ({ D3: 'SUM(C2:C3)', [`D${last}`]: `SUM(C4:C${last})` });
const keyed = (last: number): Cells => ({
  D3: 'SUMIF(A:A,A3,C:C)',
  [`D${last}`]: `SUMIF(A:A,A${last},C:C)`,
});
/** A value of each record. */
const shares = (last: number): Cells => ({ D3: 'C3*0.2', [`D${last}`]: `C${last}*0.2` });
/** The report adds a range of totals, a whole column, or the two totals. */
const someRows = (last: number): Cells => ({ B2: `SUM(Bank!D2:D${last})` });
const COLUMN: Cells = { B2: 'SUM(Bank!D:D)' };
const single = (last: number): Cells => ({ B2: `Bank!D3+Bank!D${last}` });

/** A new row 2 for a report with a range of totals: a refusal, a clear, and the row. */
const NEW_ROW: readonly Step[] = [[insert(2)], [clear('Report', 'B2')], [insert(2)]];
const moved = (last: number) => `SUM(Bank!D2:D${last + 1})`;
const without = (last: number) => `SUM(Bank!D3:D${last + 1})`;

type Steps = NonNullable<ToldCount['steps']>;
const steps = (step: Steps['step'], row: number, cells: string, more: Partial<Steps> = {}) => ({
  steps: { step, row, cells, ...more },
  below: null,
});
const QUIET: ToldCount = { steps: null, below: null };
const START = { refusal: 'filter-range-start' } as const;
const END = { refusal: 'filter-range-end' } as const;
/** The question of the first step after the insert. */
const both = (last: number) => ({
  ...START,
  formulas: `=${without(last)} =${moved(last)}`,
});

export interface CountCase {
  readonly name: string;
  readonly kind: Kind;
  readonly plan: (last: number) => {
    readonly book: Omit<CountBook, 'last'>;
    readonly steps: readonly Step[];
    readonly told: ToldCount;
    readonly reads: readonly Read[];
  };
}

/** The keyed totals after the new row 2, with the amounts of the column C not read yet. */
const keyedTotals = (last: number, amounts: string) =>
  [
    { cell: 'Bank!D4', amounts, keys: ['Bank!A4', 'Bank!A2'] },
    { cell: `Bank!D${last + 1}`, amounts: 'kept', keys: [`Bank!A${last + 1}`, 'Bank!A2'] },
  ] as const;
const keyedColumn = (last: number, rows: string) => totals(rows, 'Bank!A4', `Bank!A${last + 1}`);
/** The formula that the new row 2 needs, checked by a second count. */
const keyedOwn = (last: number) => [
  KEY_TEXT,
  ...count(keyedTotals(last, 'kept'), 'Bank!D2', keyText('Bank!A2')),
];
const FILL = [...oldText('Report!B2'), LIST, NEXT];

/** The refusal of a row, and what the user can do about it. */
const GUIDES: readonly CountCase[] = [
  {
    // The report names the range of the totals, and the editor can follow each of them.
    name: 'refused-report',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [[insert(2)]],
      told: { ...steps('change', 2, 'Report!B2', START), guide: {} },
      reads: totals(`1-${last}`, 'Bank!A3', `Bank!A${last}`),
    }),
  },
  {
    // The cell is a total itself, so the editor looks whether a formula reads it.
    name: 'refused-total',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: ranges(last), report: COLUMN },
      steps: [[insert(4)]],
      told: { ...steps('change', 4, 'Bank!D3', END), guide: {} },
      reads: [
        ...totals(`1-${last}`),
        ...isRead(bankCells(last, 2), reportCells(last, 1)),
        ...totals(`1-${last}`),
      ],
    }),
  },
  {
    // `SUBTOTAL` leaves out hidden records (18.17.7.305), so nothing is cleared for the row.
    name: 'refused-unclear',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: { ...ranges(last), D3: 'SUBTOTAL(9,C2:C3)' }, report: COLUMN },
      steps: [[insert(4)]],
      told: {
        ...steps('change', 4, 'Bank!D3', { ...END, unchangeable: 'unclear-total' }),
        guide: { unchangeable: 'unclear-total', causeCell: 'Bank!D3' },
      },
      reads: [...totals(`1-${last}`), ...isRead(bankCells(last, 2), reportCells(last, 1))],
    }),
  },
  {
    // The name holds one cell, so it goes with its own record.
    name: 'refused-name',
    kind: 'guide',
    plan: (last) => ({
      // The column is read without D3, which the user clears first. D2 still has the name.
      book: {
        totals: { D2: 'Rate', D3: 'Rate*COUNT(C2:C3)' },
        report: COLUMN,
        rate: 'Report!$B$9',
      },
      steps: [[insert(4)]],
      told: { ...steps('change', 4, 'Bank!D3', END), guide: {} },
      reads: [
        ...isRead(bankCells(last, 2), reportCells(last, 1)),
        NAMED_TEXT,
        ...totals(`1-${last}`),
        NAMED_TOTAL,
      ],
    }),
  },
  {
    // The name holds a range, so the total can take any record.
    name: 'refused-name-range',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: { D3: 'Rate*COUNT(C2:C3)' }, report: COLUMN, rate: 'Report!$B$8:$B$9' },
      steps: [[insert(4)]],
      told: {
        ...steps('change', 4, 'Bank!D3', { ...END, unchangeable: 'unclear-total' }),
        guide: { unchangeable: 'unclear-total', causeCell: 'Bank!D3' },
      },
      reads: [...isRead(bankCells(last, 1), reportCells(last, 1)), NAMED_TEXT],
    }),
  },
  {
    // The record above has the same day, so it can take the total of the deleted one.
    name: 'delete-day',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [[remove(3)]],
      told: {
        ...QUIET,
        guide: {
          causeCell: 'Bank!D3',
          moveTotal: { row: 3, cell: 'Bank!D2', formula: '=SUMIF(A:A,A2,C:C)' },
        },
      },
      reads: [...filled('Bank!D2'), ...moves('Bank!A3', 'Bank!A2')],
    }),
  },
  {
    // No record next to it has its day now, and nothing counts the one that left the day.
    name: 'delete-only-day',
    kind: 'guide',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [[typed('A2', NEW_DAY)], [remove(3)]],
      told: {
        ...steps('check', 2, 'Report!B2', { totals: 'missing Bank!D2 =SUMIF(A:A,A2,C:C)' }),
        guide: { causeCell: 'Bank!D3', moveTotal: { row: 3 } },
      },
      reads: [
        ...filled('Bank!D2'),
        ...moves('Bank!A3', 'Bank!A2'),
        ...filled('Bank!D4'),
        ...moves('Bank!A3', 'Bank!A4'),
      ],
    }),
  },
];

/** The steps before and after the insert. */
const FILLS: readonly CountCase[] = [
  {
    // The guide of the refusal kept its answer for this sheet revision.
    name: 'change',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [[insert(2)], 'show'],
      told: steps('change', 2, 'Report!B2', START),
      reads: [NOTED, LIST],
    }),
  },
  {
    // No answer is possible, so the step says why and names no cell to clear.
    name: 'change-unclear',
    kind: 'show',
    plan: (last) => ({
      book: { totals: { ...ranges(last), D3: 'SUBTOTAL(9,C2:C3)' }, report: COLUMN },
      steps: [[insert(4)], 'show'],
      told: steps('change', 4, 'Bank!D3', { ...END, unchangeable: 'unclear-total' }),
      reads: [NOTED, LIST],
    }),
  },
  {
    // An edit of the list gives a new revision, so the answer is made again, once.
    name: 'change-after-edit',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [[insert(2)], [amount('C3')], 'show'],
      told: steps('change', 2, 'Report!B2', START),
      reads: [NOTED, LIST, ...totals(`1-${last}`, 'Bank!A3', `Bank!A${last}`)],
    }),
  },
  {
    // The new row holds nothing, so the user fills it first. No cell read that sheet yet.
    name: 'fill-empty',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, 'show'],
      told: steps('fill', 2, 'Report!B2', {
        ...both(last),
        totals: 'input Bank!D2 Bank!A2 Bank!C2',
      }),
      reads: [
        ...FILL,
        ...keyedColumn(last, `1 3-${last + 1}`).map((r, k) =>
          k === 0 ? built(r, bankCells(last, 2)) : r
        ),
        ...filled('Bank!D2', 'Bank!A2', 'Bank!C2'),
        LIST,
      ],
    }),
  },
  {
    // No total has the new day.
    name: 'fill-missing',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), 'show'],
      told: steps('fill', 2, 'Report!B2', {
        ...both(last),
        totals: 'missing Bank!D2 =SUMIF(A:A,A2,C:C)',
      }),
      reads: [
        ...FILL,
        ...keyedColumn(last, `1-${last + 1}`),
        ...filled('Bank!D2', 'Bank!A2'),
        ...count(keyedTotals(last, `1-${last + 1}`), 'Bank!D2', REPORT_TEXT),
        ...keyedOwn(last),
        LIST,
      ],
    }),
  },
  {
    // The total of the first day has the row, so the two answers of the report are counted.
    name: 'fill-once',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, DAYS[0]), 'show'],
      told: steps('fill', 2, 'Report!B2', {
        ...START,
        totals: 'once Bank!D2 Bank!D4',
        enter: [`Report!B2 opening =${moved(last)}`],
      }),
      reads: [
        ...FILL,
        ...keyedColumn(last, `1-${last + 1}`),
        ...filled('Bank!D2', 'Bank!A2'),
        ...count(keyedTotals(last, `1-${last + 1}`), 'Bank!D2', REPORT_TEXT),
        ...count(keyedTotals(last, 'kept'), 'Bank!D2', REPORT_TEXT),
        LIST,
      ],
    }),
  },
  {
    // Each record has its own value in D.
    name: 'fill-share',
    kind: 'show',
    plan: (last) => ({
      book: { totals: shares(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), 'show'],
      told: steps('fill', 2, 'Report!B2', { ...both(last), totals: 'missing Bank!D2 =C2*0.2' }),
      reads: [...FILL, ...totals(`1-${last + 1}`), ...filled('Bank!D2'), RECORD_TEXT, LIST],
    }),
  },
];

/** The answers of the user. */
const ANSWERS: readonly CountCase[] = [
  {
    // The formula leaves the row out, and no total of the column has it.
    name: 'answer-left',
    kind: 'follow',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), [report('B2', without(last))]],
      told: QUIET,
      reads: [
        ...oldText('Report!B2'),
        LIST,
        ...answer('Report!B2'),
        near(`2-${last + 1}`),
        ...keyedColumn(last, `1-${last + 1}`),
        ...count(keyedTotals(last, `1-${last + 1}`), 'Bank!D2', REPORT_TEXT),
      ],
    }),
  },
  {
    // The noted text has old row numbers, so the step stays.
    name: 'answer-old',
    kind: 'follow',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), [report('B2', `SUM(Bank!D2:D${last})`)]],
      told: steps('fill', 2, 'Report!B2', {
        ...both(last),
        old: 'Report!B2',
        totals: 'missing Bank!D2 =SUMIF(A:A,A2,C:C)',
      }),
      reads: oldText('Report!B2'),
    }),
  },
  {
    // The formula takes the row in a column with a value of each record.
    name: 'answer-share',
    kind: 'follow',
    plan: (last) => ({
      book: { totals: shares(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), [report('B2', moved(last))]],
      told: steps('check', 2, 'Report!B2', { totals: 'missing Bank!D2 =C2*0.2' }),
      reads: [...oldText('Report!B2'), LIST, ...answer('Report!B2'), ...totals(`1-${last + 1}`)],
    }),
  },
];

/** The totals after the last answer, and after an insert that nothing refused. */
const CHECKS: readonly CountCase[] = [
  {
    // The report leaves the row out, as the user said, so its total is right.
    name: 'check-left',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, ...pay(2, NEW_DAY), [report('B2', without(last))], 'show'],
      told: QUIET,
      reads: [
        LIST,
        near(`2-${last + 1}`),
        ...totals('kept', 'Bank!A4', `Bank!A${last + 1}`),
        amountIn('2'),
        ...readTotals(bankCells(last, 4), reportCells(last, 1)),
        LEFT,
        ...count(keyedTotals(last, 'kept'), 'Bank!D2', []),
      ],
    }),
  },
  {
    // Two cells of the report leave the row out.
    name: 'check-left-two',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: { ...someRows(last), B3: `SUM(Bank!D2:D${last})` } },
      steps: [
        ...[[insert(2)], [clear('Report', 'B2')], [insert(2)], [clear('Report', 'B3')]],
        ...[[insert(2)], ...pay(2, NEW_DAY)],
        ...[[report('B2', without(last))], [report('B3', without(last))], 'show' as const],
      ],
      told: QUIET,
      reads: [
        LIST,
        near(`2-${last + 1}`),
        ...totals('kept', 'Bank!A4', `Bank!A${last + 1}`),
        amountIn('2'),
        ...readTotals(bankCells(last, 4), reportCells(last, 2)),
        LEFT,
        LEFT,
        ...count(keyedTotals(last, 'kept'), 'Bank!D2', []),
      ],
    }),
  },
  {
    // The report got its formula first, and no total has the new day.
    name: 'check-missing',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, [report('B2', moved(last))], ...pay(2, NEW_DAY), 'show'],
      told: steps('check', 2, 'Report!B2', { totals: 'missing Bank!D2 =SUMIF(A:A,A2,C:C)' }),
      reads: [
        LIST,
        near(`2-${last + 1}`),
        ...keyedColumn(last, `1-${last + 1}`),
        amountIn('2'),
        ...readTotals(bankCells(last, 4), reportCells(last, 1)),
        ...count(keyedTotals(last, `1-${last + 1}`), 'Bank!D2', REPORT_TEXT),
        ...keyedOwn(last),
      ],
    }),
  },
  {
    // The next snapshot of the same workbook has that answer.
    name: 'check-known',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [...NEW_ROW, [report('B2', moved(last))], ...pay(2, NEW_DAY), 'known', 'show'],
      told: steps('check', 2, 'Report!B2', { totals: 'missing Bank!D2 =SUMIF(A:A,A2,C:C)' }),
      reads: [LIST],
    }),
  },
  {
    // Nothing refused the row, so nothing read the report before. It adds two single cells.
    name: 'check-accepted',
    kind: 'show',
    plan: (last) => {
      const own = (amounts: Rows) =>
        [
          { cell: 'Bank!D3', amounts, keys: ['Bank!A3', 'Bank!A4'] },
          { cell: `Bank!D${last + 1}`, amounts: 'kept', keys: [`Bank!A${last + 1}`, 'Bank!A4'] },
        ] as const;
      const [kept, reader, bank, reported] = readTotals(bankCells(last, 4), reportCells(last, 1));
      return {
        book: { totals: keyed(last), report: single(last) },
        steps: [[insert(4)], ...pay(4, NEW_DAY), 'show'],
        told: steps('check', 4, 'Report!B2', { totals: 'missing Bank!D4 =SUMIF(A:A,A4,C:C)' }),
        reads: [
          LIST,
          near(`2-${last + 1}`),
          ...totals(`1-${last + 1}`, 'Bank!A3', `Bank!A${last + 1}`),
          amountIn('4'),
          ...[kept!, reader!, bank!, built(reported!, reportCells(last, 1))],
          ...count(own(`1-${last + 1}`), 'Bank!D4', [REPORT_TEXT[0]!, ...REPORT_TEXT]),
          KEY_TEXT,
          ...count(own('kept'), 'Bank!D4', keyText('Bank!A4')),
        ],
      };
    },
  },
  {
    // The user entered the formula that takes the row, and the row has no value in D.
    name: 'check-share',
    kind: 'show',
    plan: (last) => ({
      book: { totals: shares(last), report: someRows(last) },
      steps: [...NEW_ROW, [report('B2', moved(last))], ...pay(2, NEW_DAY), 'show'],
      told: steps('check', 2, 'Report!B2', { totals: 'missing Bank!D2 =C2*0.2' }),
      reads: [
        LIST,
        ...asked('Report!B2'),
        ...totals(`1-${last + 1}`),
        ...filled('Bank!D2'),
        RECORD_TEXT,
        otherAmount('2'),
      ],
    }),
  },
  {
    // The column has typed values, so no formula is there to give.
    name: 'check-typed',
    kind: 'show',
    plan: (last) => ({
      book: { totals: { D3: 7, [`D${last}`]: 9 }, report: someRows(last) },
      steps: [...NEW_ROW, [report('B2', moved(last))], ...pay(2, NEW_DAY), 'show'],
      told: steps('check', 2, 'Report!B2', { totals: 'input Bank!D2 Bank!D2' }),
      reads: [
        LIST,
        ...asked('Report!B2'),
        ...totals(`1-${last + 1}`),
        ...filled('Bank!D2'),
        otherAmount('2'),
      ],
    }),
  },
  {
    // The new row holds no amount yet, so no total is wrong.
    name: 'check-empty',
    kind: 'show',
    plan: (last) => ({
      book: { totals: shares(last), report: someRows(last) },
      steps: [...NEW_ROW, [report('B2', moved(last))], 'show'],
      told: QUIET,
      reads: [
        LIST,
        ...asked('Report!B2'),
        ...totals('kept'),
        ...filled('Bank!D2'),
        RECORD_TEXT,
        otherAmount(''),
        near(`3-${last + 1}`),
      ],
    }),
  },
  {
    // The user said yes for both days. The report did not change, so its cells are known.
    name: 'check-twice',
    kind: 'show',
    plan: (last) => {
      const [first, second] = ['Bank!D3', `Bank!D${last + 1}`] as const;
      return {
        book: { totals: ranges(last), report: COLUMN },
        steps: [
          ...[[insert(4)], [clear('Bank', 'D3')], [insert(4)], [clear('Bank', `D${last}`)]],
          ...[[insert(4)], ...pay(4, DAYS[1]), [formula('D3', 'SUM(C2:C4)')]],
          ...[[formula(`D${last + 1}`, `SUM(C4:C${last + 1})`)], 'show' as const],
        ],
        told: steps('check', 4, 'Report!B2', {
          totals: `twice Bank!D4 ${first} ${second}`,
          enter: [`${first} closing =SUM(C2:C3)`, `${second} closing =SUM(C5:C${last + 1})`],
        }),
        reads: [
          LIST,
          // Each answer takes the row in the column of the amounts, which holds one. The follow of
          // the last answer read that column.
          ...[...asked(first), ...totals('kept'), ...filled('Bank!C4')],
          ...[...asked(second), ...totals('kept'), ...filled('Bank!C4')],
          near(`2-${last + 1}`),
          ...totals(`1-${last + 1}`),
          amountIn('4'),
          ...readTotals(bankCells(last, 4), 'kept'),
          ...count(
            [
              { cell: first, amounts: 'kept' },
              { cell: second, amounts: 'kept' },
            ],
            'Bank!D4',
            REPORT_TEXT
          ),
          text(first),
          text(second),
        ],
      };
    },
  },
  {
    // The new row has its own total, and then its day becomes one that has a total.
    // The search for other records of that day has the totals of this revision already.
    name: 'check-twice-day',
    kind: 'show',
    plan: (last) => ({
      book: { totals: keyed(last), report: someRows(last) },
      steps: [
        ...[...NEW_ROW, [report('B2', moved(last))], ...pay(2, NEW_DAY)],
        ...[[formula('D2', 'SUMIF(A:A,A2,C:C)')], [typed('A2', DAYS[0])], 'show' as const],
      ],
      told: steps('check', 2, 'Report!B2', { totals: 'twice Bank!D2 Bank!D2 Bank!D4' }),
      reads: [
        LIST,
        near(`2-${last + 1}`),
        ...totals('kept', 'Bank!A2', 'Bank!A4', `Bank!A${last + 1}`),
        amountIn('2'),
        ...readTotals(bankCells(last, 5), reportCells(last, 1)),
        ...count(
          [
            { cell: 'Bank!D2', amounts: `1-${last + 1}`, keys: ['Bank!A2', 'Bank!A2'] },
            ...keyedTotals(last, 'kept'),
          ],
          'Bank!D2',
          REPORT_TEXT
        ),
        text('Bank!D4'),
      ],
    }),
  },
  {
    // A record with only a name in D is no total. The count of the column is not certain, so the
    // check looks for an empty key, and then gives no notice.
    name: 'check-name',
    kind: 'show',
    plan: (last) => ({
      book: { totals: { ...keyed(last), D3: 'Rate' }, report: COLUMN, rate: 'Report!$B$9' },
      steps: [[insert(4)], ...pay(4, NEW_DAY), 'show'],
      told: QUIET,
      reads: [
        LIST,
        near(`2-${last + 1}`),
        NAMED_COLUMN,
        ...totals(`1-${last + 1}`),
        NAMED_TOTAL,
        ...totals('kept', `Bank!A${last + 1}`).slice(1),
        amountIn('4'),
        // The insert read the report and did not change its formula.
        ...readTotals(bankCells(last, 4), reportCells(last, 1)),
        ...count(
          [
            { cell: 'Bank!D3' },
            {
              cell: `Bank!D${last + 1}`,
              amounts: `1-${last + 1}`,
              keys: [`Bank!A${last + 1}`, 'Bank!A4'],
            },
          ],
          'Bank!D4',
          REPORT_TEXT.slice(0, 1)
        ),
        ...filled('Bank!A4'),
      ],
    }),
  },
  {
    // Two records have a name that holds a range, so no total of the column is certain.
    name: 'check-name-range',
    kind: 'show',
    plan: (last) => ({
      book: {
        totals: { ...keyed(last), D2: 'Rate', D3: 'Rate*2' },
        report: COLUMN,
        rate: 'Report!$B$8:$B$9',
      },
      steps: [[insert(4)], ...pay(4, NEW_DAY), 'show'],
      told: QUIET,
      reads: [
        LIST,
        near(`2-${last + 1}`),
        NAMED_COLUMN,
        NAMED_COLUMN,
        ...totals(`1-${last + 1}`),
        NAMED_TOTAL,
        NAMED_TOTAL,
        ...totals('kept', `Bank!A${last + 1}`).slice(1),
      ],
    }),
  },
  {
    // The totals are right. A new value in the row itself keeps the row noted.
    name: 'settled-own',
    kind: 'follow',
    plan: (last) => ({
      book: { totals: keyed(last), report: single(last) },
      steps: [[insert(4)], ...pay(4, DAYS[1]), 'known', [typed('B4', 'Rent')]],
      told: QUIET,
      reads: [SETTLED],
    }),
  },
  {
    // The first value is in the same row of the other sheet, so the second one is looked at too.
    name: 'settled-both',
    kind: 'follow',
    plan: (last) => ({
      book: { totals: keyed(last), report: single(last) },
      steps: [
        ...[[insert(4)], ...pay(4, DAYS[1]), 'known' as const],
        [put('Report', 'B4', { type: 'number', value: 7 }), typed('B4', 'Rent')],
      ],
      told: QUIET,
      reads: [SETTLED, SETTLED],
    }),
  },
];

export const COUNT_CASES: readonly CountCase[] = [...GUIDES, ...FILLS, ...ANSWERS, ...CHECKS];

const LENS: Lens<ToldCount> = { sites: COUNT_SITES, told: toldCount, guides: true };

export function runCountCase({ name, kind, plan }: CountCase): Result<ToldCount> {
  const plans = SIZES.map((last) => {
    const p = plan(last);
    return { ...p, bytes: countBook({ ...p.book, last }) };
  });
  return {
    name,
    inputs: plans.map(({ bytes, steps }) => ({ bytes, steps })),
    expected: plans.map((p) => ({ told: p.told, reads: p.reads })),
    actual: plans.map((p) => run(p.bytes, p.steps, kind, false, LENS)),
  };
}
