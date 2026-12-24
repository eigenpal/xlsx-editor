// The checks of the close button of a status notice, with the expected result of each one. Two
// notices have the button: the steps of a refused row insert, and the rows below a filter.
//
// Five routes:
// - `press`: `mousedown` on the button, in each adapter. It keeps the keyboard where it is: in the
//   grid, in an open cell edit, or in the formula bar field. These flows let go of the mouse
//   button away from the control, so no click follows and the result belongs to the press alone.
// - `close`: `click` on the button, in each adapter, from the mouse or from Enter. The notice
//   goes, the other notice stays, and the keyboard goes to the grid.
// - `api`: `dismissRowNotice` of the instance, in core (`core-cases.ts`).
//
// The workbook has a worksheet filter over A1:D5 of `Bank` (`x:autoFilter/@ref`, ECMA-376 Part 1,
// 18.3.1.2, `CT_AutoFilter`), a balance formula in each row (`x:f`, 18.3.1.40, `CT_CellFormula`),
// and a link to one balance in `Report!B2`. The link makes an insert above row 4 a refusal with
// steps. The amount 500 typed in C6 is directly below the filter. The standard does not define
// notices or focus. The expected results follow from the documented contract of
// `dismissRowNotice` (`docs/site/content/table-editing.mdx`) and of `keepGridFocus`
// (`packages/core/src/editor/chrome-focus.ts`): a close changes no workbook data and no selection.

import { createHash } from 'node:crypto';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

/** The owner name: every check ID starts with it. */
export const OWNER = 'notice-close';
/** The adapters, in run order: one page server and browser at a time. */
export const ADAPTERS = ['react', 'vue'] as const;
export type NoticeAdapter = (typeof ADAPTERS)[number];
export const STATES = ['editable', 'read-only'] as const;
export type NoticeState = (typeof STATES)[number];
export type PageRoute = 'press' | 'close';

export const API_ROUTE = 'editor-api:XlsxEditorInstance#dismissRowNotice';
const HANDLERS: Readonly<Record<PageRoute, string>> = {
  press: 'mousedown@button.xlsx-notice-close>keepGridFocus',
  close: 'click@button.xlsx-notice-close>props.onClose',
};
/** The inventory route of a handler in one adapter. */
export const routeOf = (adapter: NoticeAdapter, route: PageRoute): string =>
  `pointer:${adapter}/Notice:${HANDLERS[route]}`;

/** Every route of this owner, with the adapters and the states that the inventory must list. */
export const SITES: readonly {
  readonly id: string;
  readonly label: string;
  readonly adapters: readonly string[];
  readonly states: readonly string[];
}[] = [
  { id: API_ROUTE, label: 'api', adapters: ['core'], states: ['editable'] },
  ...ADAPTERS.flatMap((adapter) =>
    (['press', 'close'] as const).map((route) => ({
      id: routeOf(adapter, route),
      label: `${adapter}.${route}`,
      adapters: [adapter],
      states: STATES,
    }))
  ),
];

const COLS = 'ABCD';
/** The amounts of rows 2 to 5. */
const AMOUNTS = [10, 20, 40, 80];

/**
 * The generated workbook. Each build gives the same bytes. `farRows` more rows of one number
 * start at row 1000, outside every viewport of the checks.
 */
export function noticeWorkbook(farRows = 0): Uint8Array {
  const names = ['Date', 'Payment', 'Amount', 'Balance'];
  const records = AMOUNTS.map((amount, k) => {
    const r = k + 2;
    return row(r, [c(`B${r}`, k + 1), c(`C${r}`, amount), c(`D${r}`, 0, { f: `SUM(C$1:C${r})` })]);
  });
  const far = Array.from({ length: farRows }, (_, k) => row(1000 + k, [c(`A${1000 + k}`, k)]));
  const header = row(
    1,
    names.map((name, k) => c(`${COLS[k]}1`, name))
  );
  return buildXlsx({
    sheets: [
      {
        name: 'Bank',
        headings: true,
        rows: [header, ...records, ...far].join(''),
        beforeMerges: '<autoFilter ref="A1:D5"/>',
      },
      { name: 'Report', headings: true, rows: row(2, [c('B2', 0, { f: 'Bank!D3' })]) },
    ],
  });
}

/**
 * What a user reads: the full text of each notice, and the name of its close button. In view mode, the
 * notice about the rows gives no step (`viewText`), and the steps do not show.
 */
export const NOTICES = {
  steps: {
    text: 'No row was inserted: Report!B2 can be an opening or a closing balance. Note its formula, clear the cell, and insert again. The editor then gives a formula with the new amount and one without it. The row goes above row 4 on sheet Bank.',
    label: 'Close the steps for the new row',
  },
  below: {
    text: 'Row 6 is outside the filter A1:D5. Totals and links that end at row 5 leave it out. If the record is already in the list, clear it in row 6. If not, insert a row above row 5, enter the record and any balance there, then clear it in row 6.',
    viewText: 'Row 6 is outside the filter A1:D5. Totals and links that end at row 5 leave it out.',
    label: 'Close the notice about rows outside the filter',
  },
} as const;
export type NoticeName = keyof typeof NOTICES;
/** The full text of a notice in edit mode or in view mode, or undefined when it does not show. */
export const noticeText = (name: NoticeName, viewing: boolean): string | undefined => {
  if (!viewing) return NOTICES[name].text;
  return name === 'below' ? NOTICES.below.viewText : undefined;
};

/** Where the keyboard is. `close` is a close button. */
export type Holder = 'grid' | 'editor' | 'field' | 'close' | 'more' | 'other';

/** The input of a flow, up to the keys that show where the keyboard and the notice are after it. */
export interface Flow {
  readonly route: PageRoute;
  /** The notices that show before the gesture, in the order of the page. */
  readonly shown: readonly NoticeName[];
  /** The notice whose button takes the gesture. */
  readonly target: NoticeName;
  /** The active cell, from a real press, as a 0-based row and column. */
  readonly cell: readonly [row: number, col: number];
  /** What has the keyboard: the grid, a new cell edit with the text `4`, or the field. */
  readonly from: 'grid' | 'editor' | 'field';
  /**
   * `hold`: press the button, move off it, and let go. `mouse`: a full press. `enter`: Escape and
   * Tab move the keyboard from the grid to the button below it, and Enter presses it.
   */
  readonly gesture: 'hold' | 'mouse' | 'enter';
  /** The keys after the gesture, by state. A flow runs only in the states that it names. */
  readonly keys: Readonly<Partial<Record<NoticeState, readonly string[]>>>;
}

const B3 = [2, 1] as const;
const D6 = [5, 3] as const;
const ONE = { shown: ['below'], target: 'below' } as const;
const BOTH = ['steps', 'below'] as const;
const SEVEN = ['7', 'Enter'];
/** The next amount of the row that the closed notice names. It must not bring the notice back. */
const NEXT_AMOUNT = ['6', '5', '0', 'Enter'];
const CLOSE_KEYS = { editable: NEXT_AMOUNT, 'read-only': ['ArrowUp', '7'] };

export const FLOWS = {
  'hold-grid': {
    ...ONE,
    route: 'press',
    cell: B3,
    from: 'grid',
    gesture: 'hold',
    keys: { editable: SEVEN, 'read-only': ['ArrowDown', '7'] },
  },
  'hold-draft': {
    ...ONE,
    route: 'press',
    cell: B3,
    from: 'editor',
    gesture: 'hold',
    keys: { editable: ['2', 'Enter'] },
  },
  'hold-field': {
    ...ONE,
    route: 'press',
    cell: B3,
    from: 'field',
    gesture: 'hold',
    keys: { 'read-only': ['Tab'] },
  },
  mouse: { ...ONE, route: 'close', cell: D6, from: 'grid', gesture: 'mouse', keys: CLOSE_KEYS },
  enter: { ...ONE, route: 'close', cell: D6, from: 'grid', gesture: 'enter', keys: CLOSE_KEYS },
  'steps-of-two': {
    route: 'close',
    shown: BOTH,
    target: 'steps',
    cell: B3,
    from: 'grid',
    gesture: 'mouse',
    keys: { editable: SEVEN },
  },
  'below-of-two': {
    route: 'close',
    shown: BOTH,
    target: 'below',
    cell: B3,
    from: 'grid',
    gesture: 'mouse',
    keys: { editable: SEVEN },
  },
} as const satisfies Readonly<Record<string, Flow>>;
export type FlowName = keyof typeof FLOWS;
export const flowOf = (k: PageCase): Flow => FLOWS[k.flow];

/** What a page case observed. Every count of `gesture*` ends before the next key. */
export interface Observation {
  /** The visible notices with a close button, in the order of the page, joined with `,`. */
  readonly shown: string;
  /** The events that the browser sent to a close button in the gesture. */
  readonly mousedowns: number;
  readonly clicks: number;
  /** Whether the default action of each `mousedown` was prevented. Null when none came. */
  readonly prevented: boolean | null;
  /** The keyboard while the mouse button is down. Null for a gesture with no mouse. */
  readonly held: Holder | null;
  readonly gestureFocus: Holder;
  readonly gestureLeft: string;
  readonly gestureSelection: string;
  /** The work of the gesture: calls of a `subscribe` listener, and the typed events. */
  readonly gestureNotifications: number;
  readonly gestureChanges: number;
  readonly gestureSelections: number;
  readonly gestureRejections: number;
  readonly gestureRevision: number;
  /** After the keys, from the start of the gesture. */
  readonly focus: Holder;
  readonly left: string;
  readonly selection: string;
  readonly changes: number;
  readonly rejections: number;
  readonly revision: number;
  /** The saved cells of `Bank` that differ from the save before the gesture (`cellChanges`). */
  readonly cells: string;
  readonly bytesSame: boolean;
}

/**
 * A deliberate fault of a control row, in the page or in the harness, never in the editor:
 * - `no-press`: `mousedown` on the button reaches no handler.
 * - `no-close`: `click` on the button reaches no handler.
 * - `other-notice`: the click reaches the button of the other notice.
 * - `undo`: the click undoes the entry that made the notice. The notice goes as well, so only the
 *   workbook data and the work show the fault.
 * - `mode-kept`: the harness omits the switch to view mode.
 */
export type Fault = 'no-press' | 'no-close' | 'other-notice' | 'undo' | 'mode-kept';

export interface PageCase {
  readonly check: string;
  readonly flow: FlowName;
  readonly state: NoticeState;
  readonly control: Fault | null;
}

/** A press that is let go away from the button: no work at all, and the notice stays. */
const HELD = {
  shown: 'below',
  mousedowns: 1,
  clicks: 0,
  prevented: true,
  gestureLeft: 'below',
  gestureSelection: 'B3',
  gestureNotifications: 0,
  gestureChanges: 0,
  gestureSelections: 0,
  gestureRejections: 0,
  gestureRevision: 0,
  focus: 'grid',
  left: 'below',
} as const;
/** The editor hears one close. It is no change of the workbook and no change of the selection. */
const CLOSED = {
  ...HELD,
  clicks: 1,
  held: 'grid',
  gestureFocus: 'grid',
  gestureLeft: '',
  gestureSelection: 'D6',
  gestureNotifications: 1,
  left: '',
} as const;
const ENTRY = { changes: 1, rejections: 0, revision: 1, bytesSame: false } as const;
const VIEW = { changes: 0, rejections: 1, revision: 0, cells: '', bytesSame: true } as const;
const AMOUNT = { ...ENTRY, selection: 'D7', cells: 'D6=650' } as const;
const NO_MOUSE = { mousedowns: 0, prevented: null, held: null } as const;
const IN_B3 = { ...ENTRY, selection: 'B4', cells: 'B3=7' } as const;

const EXPECTED: Readonly<Record<string, Observation>> = {
  'hold-grid.editable': { ...HELD, held: 'grid', gestureFocus: 'grid', ...IN_B3 },
  'hold-grid.read-only': { ...HELD, held: 'grid', gestureFocus: 'grid', ...VIEW, selection: 'B4' },
  // The draft `4` stays open with its caret after it, so the entry is 42.
  'hold-draft.editable': {
    ...HELD,
    held: 'editor',
    gestureFocus: 'editor',
    ...IN_B3,
    cells: 'B3=42',
  },
  // In the field, Tab moves the active cell to the right and gives the keyboard to the grid.
  'hold-field.read-only': {
    ...HELD,
    held: 'field',
    gestureFocus: 'field',
    ...VIEW,
    rejections: 0,
    selection: 'C3',
  },
  'mouse.editable': { ...CLOSED, ...AMOUNT },
  'mouse.read-only': { ...CLOSED, ...VIEW, selection: 'D5' },
  'enter.editable': { ...CLOSED, ...NO_MOUSE, ...AMOUNT },
  'enter.read-only': { ...CLOSED, ...NO_MOUSE, ...VIEW, selection: 'D5' },
  'steps-of-two.editable': {
    ...CLOSED,
    shown: 'steps,below',
    gestureLeft: 'below',
    gestureSelection: 'B3',
    left: 'below',
    ...IN_B3,
  },
  'below-of-two.editable': {
    ...CLOSED,
    shown: 'steps,below',
    gestureLeft: 'steps',
    gestureSelection: 'B3',
    left: 'steps',
    ...IN_B3,
  },
};

/** The expected observation of the route in a case. */
export const expectedOf = (k: PageCase): Observation => EXPECTED[`${k.flow}.${k.state}`]!;

/** Each flow in each of its states. */
export const ROUTE_CASES: readonly PageCase[] = (Object.keys(FLOWS) as FlowName[]).flatMap((flow) =>
  STATES.filter((state) => (FLOWS[flow] as Flow).keys[state]).map((state) => ({
    check: `${OWNER}.${FLOWS[flow].route}.${flow}.${state}`,
    flow,
    state,
    control: null,
  }))
);

const control = (fault: Fault, flow: FlowName, state: NoticeState): PageCase => ({
  check: `${OWNER}.control.${fault}.${flow}.${state}`,
  flow,
  state,
  control: fault,
});
/**
 * With no handler for the press, the browser gives the keyboard to the button. The next character
 * then goes to no cell, and Enter presses the button.
 */
const TAKEN = { prevented: false, held: 'close', gestureFocus: 'close' } as const;
const NO_WORK = { changes: 0, rejections: 0, revision: 0, cells: '', bytesSame: true } as const;

/** The controls of each adapter with the exact observation of each fault, in run order. */
export const CONTROLS: readonly { readonly k: PageCase; readonly fault: Partial<Observation> }[] = [
  {
    k: control('no-press', 'hold-grid', 'editable'),
    fault: { ...TAKEN, ...NO_WORK, left: '', selection: 'B3' },
  },
  {
    // The `2` is lost. The save commits the draft `4`.
    k: control('no-press', 'hold-draft', 'editable'),
    fault: {
      ...TAKEN,
      ...NO_WORK,
      focus: 'editor',
      left: '',
      selection: 'B3',
      cells: 'B3=4',
      bytesSame: false,
    },
  },
  {
    // Tab moves from the close button to the message details button. The active cell stays at B3.
    k: control('no-press', 'hold-field', 'read-only'),
    fault: { ...TAKEN, focus: 'more', selection: 'B3' },
  },
  {
    // The press alone keeps the keyboard in the grid. The notice stays.
    k: control('no-close', 'mouse', 'editable'),
    fault: { gestureLeft: 'below', gestureNotifications: 0, left: 'below' },
  },
  {
    k: control('no-close', 'enter', 'read-only'),
    fault: {
      gestureLeft: 'below',
      gestureFocus: 'close',
      gestureNotifications: 0,
      ...NO_WORK,
      focus: 'close',
      left: 'below',
      selection: 'D6',
    },
  },
  {
    k: control('other-notice', 'steps-of-two', 'editable'),
    fault: { clicks: 2, gestureLeft: 'steps', left: 'steps' },
  },
  {
    // The undo clears C6 and selects it. The next amount then goes to C6.
    k: control('undo', 'mouse', 'editable'),
    fault: {
      gestureSelection: 'C6',
      gestureChanges: 1,
      gestureSelections: 1,
      gestureRevision: 1,
      changes: 2,
      revision: 2,
      left: 'below',
      selection: 'C7',
      cells: 'C6=650',
    },
  },
  {
    // The `7` opens a cell edit in place of a refusal, and the save commits it.
    k: control('mode-kept', 'mouse', 'read-only'),
    fault: { focus: 'editor', rejections: 0, cells: 'D5=7', bytesSame: false },
  },
];

export const ALL_CASES: readonly PageCase[] = [...ROUTE_CASES, ...CONTROLS.map(({ k }) => k)];

/** The exact observation of the fault of a control, or null for a route case. */
export function faultOf(k: PageCase): Observation | null {
  const found = CONTROLS.find((row) => row.k.check === k.check);
  return found ? { ...expectedOf(k), ...found.fault } : null;
}

/** Whether the harness switches to view mode before the gesture. */
export const toView = (k: PageCase): boolean =>
  k.state === 'read-only' && k.control !== 'mode-kept';

/** The digest of the workbook and of the input of one check. */
export const digestOf = (bytes: Uint8Array, ...input: readonly unknown[]): string =>
  createHash('sha256').update(bytes).update('\u0000').update(JSON.stringify(input)).digest('hex');

let book: Uint8Array | undefined;
export const inputDigest = (
  adapter: NoticeAdapter,
  k: PageCase,
  bytes = (book ??= noticeWorkbook())
): string => digestOf(bytes, adapter, k.check, k.state, flowOf(k), toView(k), k.control);
