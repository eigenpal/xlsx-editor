// The Enter and Tab cases of the grid (`packages/core/src/editor/grid-keys.ts`), on a protected
// sheet with a hidden row 2 and a hidden column B (`gated`, `evidence.ts`). Both keys pass hidden
// rows and columns (`range-cycle.ts`). Inside a selection of many cells they move the active cell
// and keep the selection. In a selection of several ranges they go on to the next range. With no
// other shown cell they leave the selection. Enter after a run of Tab goes down to the column where
// the run started (`tab-return.ts`). Tab at the edge of the grid leaves it to the browser and ends
// the run. After typed text that a locked cell refused, both keys stay (`held-entry.ts`). In view
// mode a typed character is refused as a command, so the keys still move. No case edits the
// workbook.
//
// Each `want` was written from the key table of `grid-keys.ts` and the rules of the modules above,
// not from a run. A case makes no claim about where the browser puts the focus that leaves the grid.

import type { RouteCase, RouteStep } from './route-cases.ts';
import type { SubjectKey } from './subjects.ts';

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const RESET: RouteStep = { k: 'reset' };
const press = (key: string): RouteStep => ({ k: 'press', key });
const refer = (ref: string): RouteStep => ({ k: 'refer', ref, as: 'selected' });

interface Move {
  readonly name: string;
  readonly subject: SubjectKey;
  readonly role: RouteCase['role'];
  readonly expected: string;
  /** The selection before the keys. */
  readonly from: string;
  readonly keys: readonly string[];
  /** The active cell and the whole selection after the keys. */
  readonly to: readonly [active: string, selection: string];
  /** False when the browser takes the last key. */
  readonly prevented?: boolean;
  readonly refusal?: string;
}

/** The moves that give the same answer in both modes. */
const MOVES: readonly Move[] = [
  {
    name: 'enter-next-in-range',
    subject: 'gridEnterNext',
    role: 'positive',
    expected: 'next-in-range',
    from: 'A1:C3',
    keys: ['Enter'],
    to: ['A3', 'A1:C3'],
  },
  {
    name: 'enter-next-range',
    subject: 'gridEnterNext',
    role: 'positive',
    expected: 'next-range',
    from: 'C3 A1 D4',
    keys: ['Enter', 'Enter'],
    to: ['A1', 'C3 A1 D4'],
  },
  {
    name: 'tab-next-in-range',
    subject: 'gridTabNext',
    role: 'positive',
    expected: 'next-in-range',
    from: 'A1:C3',
    keys: ['Tab'],
    to: ['C1', 'A1:C3'],
  },
  {
    name: 'tab-next-range',
    subject: 'gridTabNext',
    role: 'positive',
    expected: 'next-range',
    from: 'C3 A1 D4',
    keys: ['Tab', 'Tab'],
    to: ['A1', 'C3 A1 D4'],
  },
  {
    name: 'enter-steps',
    subject: 'gridEnterSelect',
    role: 'positive',
    expected: 'next-shown-row',
    from: 'A1',
    keys: ['Enter'],
    to: ['A3', 'A3'],
  },
  {
    name: 'tab-steps',
    subject: 'gridTabSelect',
    role: 'positive',
    expected: 'next-shown-column',
    from: 'A1',
    keys: ['Tab'],
    to: ['C1', 'C1'],
  },
  {
    // The second Enter goes down in column A: the first one started no run at C1.
    name: 'enter-starts-no-run',
    subject: 'gridEnterRun',
    role: 'positive',
    expected: 'run-column-once',
    from: 'A1',
    keys: ['Tab', 'Enter', 'Enter'],
    to: ['A4', 'A4'],
  },
  {
    name: 'tab-run-returns',
    subject: 'gridTabRun',
    role: 'positive',
    expected: 'run-column',
    from: 'A1',
    keys: ['Tab', 'Tab', 'Enter'],
    to: ['A3', 'A3'],
  },
  {
    name: 'tab-leaves-grid',
    subject: 'gridTabLeave',
    role: 'positive',
    expected: 'browser-takes-key',
    from: 'C1',
    keys: ['Shift+Tab', 'Shift+Tab'],
    to: ['A1', 'A1'],
    prevented: false,
  },
];

/** The near misses of each move, in edit mode. */
const CONTROLS: readonly Move[] = [
  {
    // A2 is hidden, so the range shows no other cell and Enter leaves it.
    name: 'enter-range-shows-one',
    subject: 'gridEnterSelect',
    role: 'control',
    expected: 'leaves-range',
    from: 'A1:A2',
    keys: ['Enter'],
    to: ['A3', 'A3'],
  },
  {
    // B1 is hidden.
    name: 'tab-range-shows-one',
    subject: 'gridTabSelect',
    role: 'control',
    expected: 'leaves-range',
    from: 'A1:B1',
    keys: ['Tab'],
    to: ['C1', 'C1'],
  },
  ...(
    [
      ['enter-refused-range-stays', 'gridEnterNext', 'A1:C3', 'Enter'],
      ['tab-refused-range-stays', 'gridTabNext', 'A1:C3', 'Tab'],
      ['enter-refused-cell-stays', 'gridEnterSelect', 'A1', 'Enter'],
      ['tab-refused-cell-stays', 'gridTabSelect', 'A1', 'Tab'],
    ] as const
  ).map(([name, subject, from, key]): Move => ({
    name,
    subject,
    role: 'control',
    expected: 'refused-stays',
    from,
    keys: ['7', key],
    to: ['A1', from],
    refusal: 'locked',
  })),
  {
    // The first Enter took the run column. An arrow ended this run before the Enter.
    name: 'enter-after-arrow',
    subject: 'gridEnterRun',
    role: 'control',
    expected: 'no-run-column',
    from: 'A1',
    keys: ['Tab', 'ArrowDown', 'Enter'],
    to: ['C4', 'C4'],
  },
  {
    name: 'tab-run-arrow-ends',
    subject: 'gridTabRun',
    role: 'control',
    expected: 'no-run-column',
    from: 'A1',
    keys: ['Tab', 'ArrowRight', 'Enter'],
    to: ['D3', 'D3'],
  },
  {
    name: 'tab-inside-grid',
    subject: 'gridTabLeave',
    role: 'control',
    expected: 'grid-takes-key',
    from: 'C1',
    keys: ['Shift+Tab'],
    to: ['A1', 'A1'],
  },
];

/** In view mode the typed character is no refused entry of the cell, so the key moves. */
const VIEW_CONTROLS: readonly Move[] = (
  [
    ['enter-typed-moves', 'gridEnterNext', 'Enter', 'A3'],
    ['tab-typed-moves', 'gridTabNext', 'Tab', 'C1'],
  ] as const
).map(([name, subject, key, active]) => ({
  name,
  subject,
  role: 'control',
  expected: 'view-mode-moves',
  from: 'A1:C3',
  keys: ['7', key],
  to: [active, 'A1:C3'],
}));

function caseOf(m: Move, mode: 'edit' | 'view'): RouteCase {
  const keys = m.keys.map(press);
  return {
    name: `keys.${mode === 'view' ? 'view-' : ''}${m.name}`,
    subjects: { react: m.subject, vue: m.subject },
    state: mode === 'view' ? 'read-only' : 'editable',
    role: m.role,
    expected: m.expected,
    mode,
    book: 'gated',
    // The reset clears the default state of the keys before the last one.
    steps: [FOCUS_GRID, refer(m.from), ...keys.slice(0, -1), RESET, ...keys.slice(-1)],
    want: {
      focused: 'true',
      selected: 'true',
      active: m.to[0],
      selectionRef: m.to[1],
      prevented: m.prevented ?? true,
      refusal: m.refusal ?? null,
      editing: false,
      edits: 0,
    },
  };
}

/** Leaving the grid ends the Tab run: Enter in the focused grid goes down from A1, not from C1. */
const LEFT: RouteCase = {
  name: 'keys.tab-leave-ends-run',
  subjects: { react: 'gridTabLeave', vue: 'gridTabLeave' },
  state: 'editable',
  role: 'positive',
  expected: 'run-ended',
  mode: 'edit',
  book: 'gated',
  steps: [
    { k: 'focusGrid' },
    refer('C1'),
    press('Shift+Tab'),
    press('Shift+Tab'),
    FOCUS_GRID,
    RESET,
    press('Enter'),
  ],
  want: {
    focused: 'true',
    selected: 'true',
    active: 'A3',
    selectionRef: 'A3',
    prevented: true,
    refusal: null,
    editing: false,
    edits: 0,
  },
};

export const MOVE_CASES: readonly RouteCase[] = [
  ...MOVES.flatMap((m) => [caseOf(m, 'edit'), caseOf(m, 'view')]),
  ...CONTROLS.map((m) => caseOf(m, 'edit')),
  ...VIEW_CONTROLS.map((m) => caseOf(m, 'view')),
  LEFT,
];
