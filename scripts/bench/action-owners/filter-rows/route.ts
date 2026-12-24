// The same reads through the commands of a real editor: insert a row, enter a value, clear, undo,
// and the snapshot that each one publishes. The cases call the exported functions themselves, so
// this route proves that the hosts reach each site, and that no command builds an index in a
// notice: the editor reads each sheet for its own state first.

import type { EditorSnapshot } from '../../../../packages/core/src/editor/index.ts';
import { loaded } from '../connection-reads/fixture.ts';
import { book, type Book } from './book.ts';
import { sheetName, told, type Lens } from './run.ts';
import { NOTICE_SITES } from './sites.ts';
import { traced, type Read } from './trace.ts';

export type Editor = Awaited<ReturnType<typeof loaded>>['editor'];

const BANK = 0;
const REPORT = 1;

interface Hand {
  readonly insert: (row: number, sheet?: number) => boolean;
  readonly enter: (ref: string, text: string) => boolean;
  readonly clear: (row: number) => boolean;
  readonly undo: () => boolean;
  readonly redo: () => boolean;
}

const LAST = 5;
const FLOWS: readonly {
  readonly book: Omit<Book, 'last'>;
  readonly go: (hand: Hand) => readonly boolean[];
  readonly accepted: readonly boolean[];
  readonly told: ReturnType<typeof told>;
}[] = [
  {
    // A total, a link and a repeated balance below the filter, each undone, then two amounts.
    book: { amounts: 'Bank!$C$2:$C$5' },
    go: ({ enter, undo }) => [
      enter('C6', '=SUM(Amounts)'),
      undo(),
      enter('C6', '=C5'),
      undo(),
      enter('D6', '=D5'),
      enter('C6', '500'),
      undo(),
      undo(),
      enter('C6', '500'),
      enter('C7', '600'),
    ],
    accepted: Array.from({ length: 10 }, () => true),
    told: { steps: null, below: '6-7 A1:D5' },
  },
  {
    // Two refusals at two places, each named cell cleared, and the row in.
    book: { report: { B2: 'Bank!D3', B3: 'SUM(Bank!C$2:C4)' } },
    go: ({ insert, clear }) => [insert(4), clear(2), insert(5), clear(3), insert(4)],
    accepted: [false, true, false, true, true],
    told: {
      steps: {
        step: 'fill',
        row: 4,
        cells: 'Report!B2 Report!B3',
        refusal: 'filter-range-end',
      },
      below: null,
    },
  },
  {
    // One refusal, and the formulas that the row needs.
    book: { report: { B2: 'Bank!D3' } },
    go: ({ insert, clear }) => [insert(4), clear(2), insert(4)],
    accepted: [false, true, true],
    told: {
      steps: {
        step: 'fill',
        row: 4,
        cells: 'Report!B2',
        refusal: 'filter-record-chain',
        formulas: '=Bank!D3 =Bank!D4 Bank!D4',
      },
      below: null,
    },
  },
  {
    // The next record waits for the formula of the first one.
    book: { report: { B2: 'Bank!D3' } },
    go: ({ insert, clear }) => [insert(4), clear(2), insert(4), insert(5)],
    accepted: [false, true, true, false],
    told: {
      steps: {
        step: 'fill',
        row: 4,
        cells: 'Report!B2',
        refusal: 'filter-record-chain',
        formulas: '=Bank!D3 =Bank!D4 Bank!D4',
      },
      below: null,
    },
  },
  {
    // A cell that the user clears, and then a defined name, which the editor does not change.
    book: { report: { B2: 'Bank!D3' }, amounts: 'Bank!$C$2:$C$3' },
    go: ({ insert, clear }) => [insert(4), clear(2), insert(4)],
    accepted: [false, true, false],
    told: {
      steps: {
        step: 'change',
        row: 4,
        cells: '',
        refusal: 'filter-range-end',
        unchangeable: 'defined-name',
        restore: 'Report!B2',
      },
      below: null,
    },
  },
  {
    // A refusal, and then a row below the filter in its place.
    book: { report: { B2: 'SUM(Bank!C$2:C4)+Bank!D5' } },
    go: ({ insert, clear }) => [insert(5), clear(2), insert(6)],
    accepted: [false, true, true],
    told: {
      steps: { step: 'fill', row: 6, cells: 'Report!B2', refusal: 'filter-range-end' },
      below: '6-6 A1:D5',
    },
  },
  {
    // An amount below an entry that the workbook holds.
    book: { below: { D6: 'C5' } },
    go: ({ enter }) => [enter('C7', '600')],
    accepted: [true],
    told: { steps: null, below: '6-7 A1:D5' },
  },
  {
    // A link to an amount above an entry that the workbook holds.
    book: { below: { D7: 'C5' } },
    go: ({ enter }) => [enter('D6', '=C5')],
    accepted: [true],
    told: { steps: null, below: '6-7 A1:D5' },
  },
  {
    // A link to a total on the other sheet, and an opening balance in the noticed row.
    book: { report: { B2: 'SUM(Bank!C$1:C$5)' } },
    go: ({ clear, enter }) => [
      clear(9),
      enter('C6', '500'),
      enter('C7', '=Report!B2'),
      enter('D6', '=D5'),
    ],
    accepted: [true, true, true, true],
    told: { steps: null, below: '6-6 A1:D5' },
  },
  {
    // A row of the other sheet from before the refusal, undone, done again and undone.
    book: { report: { B2: 'Bank!D3' } },
    go: ({ insert, undo, redo }) => [insert(1, REPORT), insert(4), undo(), redo(), undo()],
    accepted: [true, false, true, true, true],
    told: {
      steps: { step: 'change', row: 4, cells: 'Report!B2', refusal: 'filter-record-chain' },
      below: null,
    },
  },
  {
    // The same row, done again after the refusal.
    book: { report: { B2: 'Bank!D3' } },
    go: ({ insert, undo, redo }) => [insert(1, REPORT), undo(), insert(4), redo()],
    accepted: [true, true, false, true],
    told: {
      steps: { step: 'change', row: 4, cells: 'Report!B3', refusal: 'filter-record-chain' },
      below: null,
    },
  },
  {
    // An amount between two refusals, undone.
    book: { report: { B2: 'Bank!D3', B3: 'SUM(Bank!C$2:C4)' } },
    go: ({ insert, enter, undo }) => [insert(4), enter('C6', '500'), insert(5), undo()],
    accepted: [false, true, false, true],
    told: {
      steps: { step: 'change', row: 5, cells: 'Report!B3', refusal: 'filter-range-end' },
      below: null,
    },
  },
];

function handOf(editor: Editor): Hand {
  const go = (sheet: number, row: number, col: number) => {
    editor.setActiveSheet(sheet);
    editor.select({ row: row - 1, col });
  };
  return {
    insert: (row, sheet = BANK) => {
      go(sheet, row, 0);
      return editor.insertRows().ok;
    },
    enter: (ref, text) => {
      go(BANK, Number(ref.slice(1)), 'ABCD'.indexOf(ref[0]!));
      return editor.enterValue(text).ok;
    },
    clear: (row) => {
      go(REPORT, row, 1);
      return editor.clearValues().ok;
    },
    undo: () => editor.undo().ok,
    redo: () => editor.redo().ok,
  };
}

export interface RouteResult {
  readonly bytes: readonly Uint8Array[];
  readonly expected: readonly object[];
  readonly actual: readonly object[];
  readonly reads: readonly Read[];
}

/** One flow of commands in an editor, and what it must give. */
export interface Flow<T extends object> {
  readonly bytes: Uint8Array;
  readonly go: (editor: Editor) => readonly boolean[];
  readonly accepted: readonly boolean[];
  readonly told: T;
}

/** Runs each flow in an editor of its own, with the reads of the sites of `lens`. */
export async function runFlows<T extends object>(
  flows: readonly Flow<T>[],
  lens: Pick<Lens<T>, 'sites' | 'told'>
): Promise<RouteResult> {
  const actual: object[] = [];
  const reads: Read[] = [];
  for (const { bytes, go } of flows) {
    const { editor } = await loaded(bytes);
    try {
      const run = traced(
        () => {
          const accepted = go(editor);
          editor.setActiveSheet(BANK);
          return { accepted, snapshot: editor.snapshot() as EditorSnapshot };
        },
        sheetName,
        lens.sites
      );
      actual.push({ accepted: run.answer.accepted, told: lens.told(run.answer.snapshot) });
      reads.push(...run.reads);
    } finally {
      editor.destroy();
    }
  }
  const expected = flows.map(({ accepted, told }) => ({ accepted, told }));
  return { bytes: flows.map((f) => f.bytes), expected, actual, reads };
}

export const runRoute = (): Promise<RouteResult> =>
  runFlows(
    FLOWS.map((f) => ({
      ...f,
      bytes: book({ ...f.book, last: LAST }),
      go: (editor: Editor) => f.go(handOf(editor)),
    })),
    { sites: NOTICE_SITES, told }
  );

/** What the route must show for each site: it runs, and it builds nothing. */
export const REACHED = { reached: true, builds: 0, cells: 0 } as const;

export function reachOf(site: string, reads: readonly Read[]) {
  const own = reads.filter((r) => r.sites.includes(site));
  const sum = (key: 'builds' | 'cells') => own.reduce((n, r) => n + r[key], 0);
  return { reached: own.length > 0, builds: sum('builds'), cells: sum('cells') };
}
