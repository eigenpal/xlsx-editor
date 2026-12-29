// The fixed checks of the height of the formula bar's content field, with their expected
// observations. Every answer is written here before a run, from the documented behavior of
// `packages/core/src/editor/formula-height.ts` and the sizes below:
//
// - A drag of the control shows a row more for each 20 pixels. The bar is `sizing` until the
//   release, so the grid keeps its place. A lost pointer and Escape go back to the first height.
// - Control with Down shows 5 rows, and Control with Up shows 1. A click on the mark does the same.
// - With the keyboard on the control, the arrows, Home, End, Enter and Space set the rows, and
//   Escape goes back to the open edit, or to the grid.
// - The keyboard, the text, the selection of the field and the workbook stay as they are.
// - The other keys of the field commit, move and cancel as they do for a field of one row.
//
// The grid is 400 pixels high beside one row. Half of it holds 10 more rows, so the limit is 11. At
// 200 pixels, the least height of the grid (120) leaves 80, so the limit is 5.
//
// The workbook, the mounted editor and the page model are the ones of the formula draft checks
// (`../formula-draft`): D1 holds the stored formula `STORED`, and E3 is empty. The standard gives no
// rule for how an editor shows a formula (`x:f`, ECMA-376 Part 1, 18.3.1.40).

import type { SubjectState } from '../../action-inventory/index.ts';
import { HOSTS, type Host, type Runtime } from './subjects.ts';

/** The height of the grid beside one row, and the smaller one, in CSS pixels. */
export const ROOM = 400;
export const SMALL_ROOM = 200;
/** Where a drag starts and where it goes, in CSS pixels: 60 pixels are 3 rows more. */
export const FROM = 100;
export const TO = 160;
/** The selection of D1 in the field: `B1:B2`. */
export const SELECTED = [5, 10] as const;
/** The text that an open edit of E3 holds. */
export const TYPED = '7';

/** What a run depends on beside the source and the workbook. */
export const runInput = () => ({ ROOM, SMALL_ROOM, FROM, TO, SELECTED, TYPED });

/**
 * The faults of the harness. Each one must change the outcome of the checks that name it:
 * - `deaf`: the event of the check never reaches a listener.
 * - `keep`: a listener that the control removes stays.
 * - `swap`: a read-only check runs in edit mode.
 */
export const FAULTS = ['deaf', 'keep', 'swap'] as const;
export type Fault = (typeof FAULTS)[number];

export interface HeightCheck {
  readonly check: string;
  readonly runtime: Runtime;
  /** The key of the subject (`subjects.ts`). */
  readonly subject: string;
  readonly state: SubjectState;
  /** The body that runs the check (`probe.ts`, `core-checks.ts`), with its argument. */
  readonly body: string;
  readonly arg: string;
  readonly expected: unknown;
  readonly faults: readonly Fault[];
}

type Row = readonly [
  subject: string,
  body: string,
  arg: string,
  editable: unknown,
  readOnly: unknown,
  readOnlyFaults?: readonly Fault[],
];

/** The field of D1 with its selection and the keyboard, at `rows` rows. */
const stored = (rows: number, sizing = false) => ({
  rows,
  sizing,
  focus: 'field',
  caret: SELECTED,
  same: true,
  editing: false,
  writes: 0,
});
/** The field of E3 with an open edit, or in view mode with none. */
const open = (rows: number, focus = 'field') => ({
  rows,
  sizing: false,
  focus,
  caret: [1, 1],
  same: true,
  editing: true,
  writes: 0,
});
const closed = (rows: number, focus = 'field') => ({
  ...open(rows, focus),
  caret: [0, 0],
  editing: false,
});

/** The answer of both modes. */
const both = (subject: string, body: string, arg: string, answer: unknown): Row => [
  subject,
  body,
  arg,
  answer,
  answer,
];

const ROUTES: readonly Row[] = [
  // 60 pixels down: 4 rows at once, and the grid keeps its place.
  both('press', 'drag', 'pointerdown', { ...stored(4, true), cost: 0 }),
  both('move', 'drag', 'pointermove', { ...stored(4, true), cost: 0 }),
  // After the release, a move belongs to no drag.
  both('release', 'drag', 'pointerup', { ...stored(4), cost: 0 }),
  both('cancel', 'drag', 'pointercancel', { ...stored(1), cost: 0 }),
  both('lost', 'drag', 'lostpointercapture', { ...stored(1), cost: 0 }),
  both('click', 'click', '', { first: stored(5), second: stored(1) }),
  both('field-up', 'field', 'ArrowUp', { taken: true, before: 5, ...stored(1) }),
  both('drag-escape-take', 'drag-escape', 'take', { taken: true, reached: false }),
  // Escape ends the drag only: the open edit keeps its text.
  ['drag-escape-back', 'drag-escape', 'back', open(1), closed(1), ['deaf', 'swap']],
  both('escape-take', 'control-escape', 'take', { taken: true, reached: false }),
  both('escape-grid', 'control-escape', 'stored', { ...stored(1), focus: 'grid' }),
  // View mode has no open edit, so Escape goes to the grid.
  ['escape-field', 'control-escape', 'open', open(1), closed(1, 'grid'), ['deaf', 'swap']],
];

/** The keys of the control and of the field that name no key in the source. */
const DYNAMIC: readonly (readonly [string, string, string, unknown])[] = [
  ['field-down', 'field', 'ArrowDown', { taken: true, before: 1, ...stored(5) }],
  ['control-take', 'control-keys', 'take', { taken: true, reached: false }],
  [
    'control-rows',
    'control-keys',
    'rows',
    // Two down, one up, End, Home, Enter for the last height, and Space for one row. A key with
    // Shift belongs to the page.
    { ...stored(1), rows: [2, 3, 2, 11, 1, 11, 1, 1], focus: 'control' },
  ],
  // End, then Home and a smaller window, then End again.
  ['control-limit', 'control-keys', 'limit', { rows: [11, 1, 5], most: '5' }],
];

const LIFE: Readonly<Record<'active' | 'disposed', readonly [string, unknown, readonly Fault[]]>> =
  {
    // Another bar of the same editor shows the rows that the user chose, with its own listener.
    active: ['again', { before: 5, live: 1, after: 5, next: 1 }, ['keep']],
    // The bar goes during a drag: Escape is for the page again, and no listener stays.
    disposed: ['gone', { during: 2, live: 0, taken: false, reached: true }, ['keep']],
  };

/**
 * A commit from a tall field moves the active cell from E3 and gives the grid the keyboard. View
 * mode only moves it. Escape cancels the open edit, or leaves the field. The rows stay.
 */
const after = (cell: string, value: string, writes: number, focus = 'grid') => ({
  taken: true,
  rows: 5,
  cell,
  value,
  editing: false,
  focus,
  writes,
});
const FIELD: readonly (readonly [string, string, unknown, unknown])[] = [
  ['enter', 'Enter', after('E4', TYPED, 1), after('E4', '', 0)],
  ['shift-enter', 'Shift+Enter', after('E2', TYPED, 1), after('E2', '', 0)],
  ['tab', 'Tab', after('F3', TYPED, 1), after('F3', '', 0)],
  ['shift-tab', 'Shift+Tab', after('D3', TYPED, 1), after('D3', '', 0)],
];
const ESCAPES: readonly (readonly [string, string, unknown])[] = [
  ['escape-cancel', 'open', after('E3', '', 0)],
  ['escape-cancel-second', 'open', after('E3', '', 0)],
  ['escape-leave', 'empty', after('E3', '', 0)],
  ['escape-leave-second', 'empty', after('E3', '', 0)],
];

const check = (
  runtime: Runtime,
  subject: string,
  state: SubjectState,
  body: string,
  arg: string,
  expected: unknown,
  faults: readonly Fault[]
): HeightCheck => ({
  check: `formula-height.${runtime}.${subject.replace(/^(react|vue)-/, 'field-')}.${state}`,
  runtime,
  subject,
  state,
  body,
  arg,
  expected,
  faults,
});

/** The checks of one adapter. */
export function hostChecks(host: Host): HeightCheck[] {
  const modes = (subject: string, body: string, arg: string, edit: unknown, view: unknown) => [
    check(host, subject, 'editable', body, arg, edit, ['deaf']),
    check(host, subject, 'read-only', body, arg, view, ['deaf']),
  ];
  return [
    ...ROUTES.flatMap(([subject, body, arg, edit, view, faults]) => [
      check(host, subject, 'editable', body, arg, edit, ['deaf']),
      check(host, subject, 'read-only', body, arg, view, faults ?? ['deaf']),
    ]),
    ...DYNAMIC.map(([subject, body, arg, answer]) =>
      check(host, subject, 'active', body, arg, answer, ['deaf'])
    ),
    ...(['active', 'disposed'] as const).map((state) => {
      const [arg, answer, faults] = LIFE[state];
      return check(host, 'destroy', state, 'life', arg, answer, faults);
    }),
    ...FIELD.flatMap(([key, chord, edit, view]) =>
      modes(`${host}-${key}`, 'commit', chord, edit, view)
    ),
    ...ESCAPES.flatMap(([key, start, answer]) =>
      modes(`${host}-${key}`, 'leave', start, answer, answer)
    ),
  ];
}

/**
 * The Escape listener of a drag lives from the press to the end of the drag: during a drag, after a
 * release that kept 4 rows, during a second drag, and after a cleanup in the middle of a drag.
 */
export function coreChecks(): HeightCheck[] {
  const one = (state: SubjectState, expected: unknown, faults: readonly Fault[]) =>
    check('core', 'drag-listener', state, 'listener', state, expected, faults);
  // The control itself has one key listener more, until its cleanup.
  return [
    one('active', { live: 2, taken: true, rows: 1 }, ['deaf']),
    one('inactive', { live: 1, taken: false, rows: 4 }, ['keep']),
    one('reopened', { live: 2, taken: true, rows: 1 }, ['deaf', 'keep']),
    one('disposed', { live: 0, taken: false, rows: 1 }, ['keep']),
  ];
}

export const allChecks = (): HeightCheck[] => [...coreChecks(), ...HOSTS.flatMap(hostChecks)];
