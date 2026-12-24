// The cases for a changed key of a record (`change-sites.ts`). Each one opens a list with a total for
// each day (`count-book.ts`) in a real store, and measures the follow of its last change (`run.ts`).
// The workbook is just open, so no earlier note helps.
//
// The expected reads come from the source, in the order of its calls, and never from a run. Each
// case runs with 4 records and with 500. A change of another column makes one lookup of its sheet.
//
// The sums are `SUM` (ECMA-376 Part 1, 18.17.7.306) and `SUMIF` (18.17.7.307).

import { amount, formula, put } from './case-parts.ts';
import type { Result } from './cases.ts';
import { CHANGE_SITES, type ChangeSite } from './change-sites.ts';
import { countBook, DAYS, type CountBook } from './count-book.ts';
import { handOf } from './count-route.ts';
import { readsOf } from './expected-reads.ts';
import { runFlows, type Flow, type RouteResult } from './route.ts';
import { run, toldCount, type Lens, type Step, type ToldCount } from './run.ts';
import type { Read } from './trace.ts';

/** The last record row of the small and of the large workbook. */
const SIZES = [5, 501] as const;
const NEW_DAY = '2026-11-30';
const { w, at, over } = readsOf<ChangeSite>();

const LIST = w('changedList.w1', 'withChangedRows.w1');
/** The formulas near the changed row, for the first change of the list. */
const near = (last: number) =>
  over(`2-${last}`, 'readKeyColumns.s1', 'keyColumns.s1', 'noteRange.s1', 'withChangedRows.s1');
/** The key before and after the change. */
const keys = (ref: string): readonly Read[] => [
  at(ref, 'keyAt.s1', 'noteRange.s2', 'withChangedRows.s1'),
  at(ref, 'keyAt.s1', 'noteRange.s3', 'withChangedRows.s1'),
];
/** The rows of a clear. It takes their numbers and visits no cell of them. */
const CLEARED = over('', 'noteRange.s4', 'withChangedRows.s1');
/** The sheets of the formulas that had the record. */
const LEFT = w('leftOut.w1', 'wrongRows.w1', 'withChangedRows.w2');
/** The other records with the key of a record with a total. */
const dayKey = (ref: string) =>
  at(ref, 'keyAt.s1', 'sameDay.s1', 'wrongRows.s1', 'withChangedRows.s2');
const dayRows = (last: number) =>
  over(`2-${last}`, 'sameDay.s2', 'wrongRows.s1', 'withChangedRows.s2');

const typed = (ref: string, value: string) => put('Bank', ref, { type: 'string', value });
const book = (last: number): Omit<CountBook, 'last'> => ({
  totals: { D3: 'SUMIF(A:A,A3,C:C)', [`D${last}`]: `SUMIF(A:A,A${last},C:C)` },
  report: { B2: `SUM(Bank!D2:D${last})` },
});

const QUIET: ToldCount = { steps: null, below: null };
const check = (row: number, totals: string): ToldCount => ({
  steps: { step: 'check', row, cells: 'Report!B2', totals },
  below: null,
});
const MISSING = check(2, 'missing Bank!D2 =SUMIF(A:A,A2,C:C)');

interface ChangeCase {
  readonly name: string;
  readonly plan: (last: number) => {
    readonly steps: readonly Step[];
    readonly told: ToldCount;
    readonly reads: readonly Read[];
  };
}

export const CHANGE_CASES: readonly ChangeCase[] = [
  {
    // The first change of the list reads the formulas near its row.
    name: 'amount',
    plan: (last) => ({
      steps: [[amount('C2')]],
      told: QUIET,
      reads: [LIST, near(last)],
    }),
  },
  {
    // The next one has that answer, also for the new revision of the sheet.
    name: 'amount-again',
    plan: () => ({
      steps: [[amount('C2')], [amount('C4')]],
      told: QUIET,
      reads: [LIST],
    }),
  },
  {
    // A formula can make a new key column, so its rows are read again.
    name: 'amount-after-formula',
    plan: (last) => ({
      steps: [[amount('C2')], [formula('B4', '1+1')], [amount('C4')]],
      told: QUIET,
      reads: [LIST, near(last)],
    }),
  },
  {
    // The sheet has no filter.
    name: 'report-value',
    plan: () => ({
      steps: [[put('Report', 'H21', { type: 'number', value: 5 })]],
      told: QUIET,
      reads: [LIST],
    }),
  },
  {
    name: 'other-day',
    plan: (last) => ({
      steps: [[typed('A2', DAYS[1])]],
      told: QUIET,
      reads: [LIST, near(last), ...keys('Bank!A2')],
    }),
  },
  {
    name: 'new-day',
    plan: (last) => ({
      steps: [[typed('A2', NEW_DAY)]],
      told: MISSING,
      reads: [LIST, near(last), ...keys('Bank!A2'), LEFT],
    }),
  },
  {
    // The record is missing already, so another new day looks for no formula.
    name: 'new-day-again',
    plan: () => ({
      steps: [[typed('A2', NEW_DAY)], [typed('A2', '2026-11-29')]],
      told: MISSING,
      reads: [LIST, ...keys('Bank!A2')],
    }),
  },
  {
    // The record with the total of its day. Row 2 has the same day.
    name: 'day-of-total',
    plan: (last) => ({
      steps: [[typed('A3', NEW_DAY)]],
      told: MISSING,
      reads: [
        LIST,
        near(last),
        ...keys('Bank!A3'),
        dayKey('Bank!A3'),
        dayRows(last),
        LEFT,
        dayKey('Bank!A3'),
        dayRows(last),
      ],
    }),
  },
  {
    // Its new day has a total, so the record is counted twice. That one is enough for its new day.
    name: 'total-twice',
    plan: (last) => ({
      steps: [[typed('A3', DAYS[1])]],
      told: check(3, `twice Bank!D3 Bank!D3 Bank!D${last}`),
      reads: [LIST, near(last), ...keys('Bank!A3'), LEFT, dayKey('Bank!A3'), dayRows(last), LEFT],
    }),
  },
  {
    // Each record of the clear that exists. No total had its empty key, so no more is known.
    name: 'clear-days',
    plan: (last) => ({
      steps: [[{ op: 'clearValues', sheet: 'Bank', ref: 'A1:A2' }]],
      told: check(2, 'input Bank!D2 Bank!A2'),
      reads: [LIST, CLEARED, near(last), ...keys('Bank!A2'), LEFT],
    }),
  },
  {
    name: 'clear-amounts',
    plan: (last) => ({
      steps: [[{ op: 'clearValues', sheet: 'Bank', ref: 'C2:C3' }]],
      told: QUIET,
      reads: [LIST, CLEARED, near(last)],
    }),
  },
];

const LENS: Lens<ToldCount> = { sites: CHANGE_SITES, told: toldCount, guides: false };

export function runChangeCase({ name, plan }: ChangeCase): Result<ToldCount> {
  const plans = SIZES.map((last) => {
    const p = plan(last);
    return { ...p, bytes: countBook({ ...book(last), last }) };
  });
  return {
    name,
    inputs: plans.map(({ bytes, steps }) => ({ bytes, steps })),
    expected: plans.map((p) => ({ told: p.told, reads: p.reads })),
    actual: plans.map((p) => run(p.bytes, p.steps, 'follow', false, LENS)),
  };
}

type Hand = ReturnType<typeof handOf>;
interface ChangeFlow extends Omit<Flow<ToldCount>, 'bytes' | 'go'> {
  readonly go: (hand: Hand) => readonly boolean[];
}
/** The same changes through the commands of an editor. */
const FLOWS: readonly ChangeFlow[] = [
  {
    // A payment gets a new day, its total, and then the first day again.
    go: ({ enter }) => [
      enter('Bank!A2', `'${NEW_DAY}`),
      enter('Bank!D2', '=SUMIF(A:A,A2,C:C)'),
      enter('Bank!A2', `'${DAYS[0]}`),
    ],
    accepted: [true, true, true],
    told: check(2, 'twice Bank!D2 Bank!D2 Bank!D3'),
  },
  {
    go: ({ enter }) => [enter('Bank!A3', `'${NEW_DAY}`)],
    accepted: [true],
    told: MISSING,
  },
  {
    // Two days leave the list at once.
    go: ({ clearRange }) => [clearRange('Bank!A2', 'Bank!A3')],
    accepted: [true],
    told: check(2, 'input Bank!D2 Bank!A3'),
  },
];

export const runChangeRoute = (): Promise<RouteResult> =>
  runFlows(
    FLOWS.map(({ go, ...f }): Flow<ToldCount> => ({
      ...f,
      bytes: countBook({ ...book(5), last: 5 }),
      go: (editor) => go(handOf(editor)),
    })),
    { sites: CHANGE_SITES, told: toldCount }
  );
