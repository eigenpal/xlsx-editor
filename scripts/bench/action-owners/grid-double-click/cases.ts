// These checks exercise the listeners that decide what a double-click on the grid acts on, in both
// adapters (`ROUTES`). Each case uses real presses in the browser, with a paint while the button is
// down.
// The browser decides whether to send `dblclick`. The next keys show whether the gesture opened
// a cell editor or selected a range. Each case and control defines the expected result for the
// `editable` and `read-only` states before the test runs.
//
// The generated workbook holds one worksheet with a number in each cell of A1:C4: 100 times the
// row plus the column, so B2 is 202. Each cell is an `x:c` (ECMA-376 Part 1, 18.3.1.4, `CT_Cell`)
// with one `x:v` (18.3.1.96, `ST_Xstring`). A double-click edits the active cell, and a drag
// selects a range (`x:selection/@activeCell` and `@sqref`, 18.3.1.78, `CT_Selection`).
//
// The flows, from A1 selected:
// - `edit`: two presses on B2 open the editor with `202`. The typed `7` and Enter commit `2027`.
// - `drag`: a press on B2, then a press that drags to C4, select B2:C4 and open no editor.
//   Delete clears the range.
// - `drag-back`: the drag comes back to B2 before the release. Delete clears B2 only.
// - `shift`: two presses on C4 with Shift select A1:C4. Delete clears it.
// - `two-cells`: a press on each side of the border of B2 and C2 selects C2. Delete clears it.
// - `moved`: between two presses at one place on B3, the page moves the grid down by one row, so
//   the second press is on B2. The browser sends one `dblclick`, and the editor opens on B3 with
//   `302`. The typed `7` and Enter commit `3027` there, and B2 keeps its value.
// One flow exercises each other listener of the gesture:
// - `tap`: with a draft of 55 in B3, two taps on B2, which the browser sends to the cell editor
//   beside it. The draft commits, and the editor opens on B2.
// - `covered`: a message covers B3 after the first press. The second one, on the message, still
//   edits B3. `covered-third`: a third press selects its whole text, so `7` replaces it.
// - `covered-shift`: the same presses with Shift select A1:B3. The second one leaves the focus on
//   the grid, so `7` replaces the active cell A1.
// - `message`: a later press on the message, which the browser counts as a first one, is for the
//   message. The focus leaves the grid, and `7` changes no cell.
// - `moved-third`: as `moved`, and a third press selects the whole text of B3.
// - `released`: the page takes the capture of the pointer from the grid during a press on B2. The
//   pointer then goes to C4, and extends nothing. Delete clears B2 only.
// In view mode, each flow selects the same cells, the edit and each key are refused with
// `view-mode`, and the saved bytes stay the same.
//
// Each control breaks the route, the paint or the state on purpose, in the page or the harness
// only, never in the editor source. It states its own exact observation (`faultOf`).

import { createHash } from 'node:crypto';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';

/** The owner name: every check ID starts with it. */
export const OWNER = 'grid-double-click';
/** The adapters, in run order: one adapter's browser and page server at a time. */
export const ADAPTERS = ['react', 'vue'] as const;
export type ClickAdapter = (typeof ADAPTERS)[number];
/** The states of the route in the inventory. */
export const STATES = ['editable', 'read-only'] as const;
export type ClickState = (typeof STATES)[number];

const DOUBLE = 'pointer:core/bindSurface:dblclick@els.stage>inline';
/** The inventory route that each flow exercises. */
export const ROUTES = {
  edit: DOUBLE,
  drag: DOUBLE,
  'drag-back': DOUBLE,
  shift: DOUBLE,
  'two-cells': DOUBLE,
  moved: DOUBLE,
  tap: 'pointer:core/CellEditor.constructor:pointerdown@_>inline',
  covered: 'pointer:core/bindStripPress:dblclick@root>inline',
  'covered-third': 'pointer:core/bindStripPress:click@root>inline',
  'covered-shift': 'pointer:core/bindStripPress:mousedown@root>inline',
  message: 'pointer:core/bindStripPress:pointerdown@root>inline',
  'moved-third': 'pointer:core/bindSurface:click@els.stage>inline',
  released: 'pointer:core/bindSurface:lostpointercapture@els.stage>s.pointer.lost(_)',
} as const;
export type Flow = keyof typeof ROUTES;
export const FLOWS = Object.keys(ROUTES) as readonly Flow[];

/** A deliberate fault of a control row. */
export type Fault =
  | 'absent-consumer'
  | 'canvas-removed'
  | 'drag-opens'
  | 'mode-kept'
  | 'moved-unanswered'
  | 'tap-unanswered'
  | 'covered-unanswered'
  | 'covered-third-unanswered'
  | 'focus-lost'
  | 'series-kept'
  | 'moved-third-unanswered'
  | 'capture-ignored';

/**
 * A pointer target: the middle of a cell, 1 pixel left or right of its right border, or 3 pixels
 * above its bottom border.
 */
export interface Target {
  readonly row: number;
  readonly col: number;
  readonly at: 'middle' | 'before-border' | 'after-border' | 'above-border';
}
const middle = (r: number, col: number): Target => ({ row: r, col, at: 'middle' });
const B2 = middle(1, 1);
const B3 = middle(2, 1);
const C4 = middle(3, 2);

/** The input of a flow: the path of each press, whether Shift is down, and the keys after it. */
export interface Gesture {
  readonly presses: readonly (readonly Target[])[];
  readonly shift: boolean;
  readonly keys: readonly string[];
  /** The page moves the grid down by one row between the presses, and the pointer stays. */
  readonly moves?: true;
  /** A message covers the place of the first press after it, and the pointer stays. */
  readonly covers?: true;
  /** The browser counts each press as a first one. */
  readonly apart?: true;
  /** Each press is a tap on a touch screen. */
  readonly touch?: true;
  /** A draft in B3 before the first press. */
  readonly draft?: string;
  /** The page takes the capture of the pointer from the grid after the first press paints. */
  readonly releases?: true;
}
/** Escape closes an editor that a fault opened. On the grid it changes no cell. */
const CLEAR = ['Delete', 'Escape'];
export const GESTURES: Readonly<Record<Flow, Gesture>> = {
  edit: { presses: [[B2], [B2]], shift: false, keys: ['7', 'Enter'] },
  drag: { presses: [[B2], [B2, C4]], shift: false, keys: CLEAR },
  'drag-back': { presses: [[B2], [B2, C4, B2]], shift: false, keys: CLEAR },
  shift: { presses: [[C4], [C4]], shift: true, keys: CLEAR },
  'two-cells': {
    presses: [[{ ...B2, at: 'before-border' }], [{ ...B2, at: 'after-border' }]],
    shift: false,
    keys: CLEAR,
  },
  moved: { presses: [[B3], [B3]], shift: false, keys: ['7', 'Enter'], moves: true },
  // So near B3 that the browser sends the taps to the cell editor there.
  tap: {
    presses: [[{ ...B2, at: 'above-border' }], [{ ...B2, at: 'above-border' }]],
    shift: false,
    keys: ['7', 'Enter'],
    touch: true,
    draft: '55',
  },
  covered: { presses: [[B3], [B3]], shift: false, keys: ['7', 'Enter'], covers: true },
  'covered-third': {
    presses: [[B3], [B3], [B3]],
    shift: false,
    keys: ['7', 'Enter'],
    covers: true,
  },
  'covered-shift': { presses: [[B3], [B3]], shift: true, keys: ['7', 'Enter'], covers: true },
  message: { presses: [[B3], [B3]], shift: false, keys: ['7', 'Enter'], covers: true, apart: true },
  'moved-third': { presses: [[B3], [B3], [B3]], shift: false, keys: ['7', 'Enter'], moves: true },
  released: { presses: [[B2, C4]], shift: false, keys: CLEAR, releases: true },
};

const ROWS = 4;
const COLS = 3;
/** The references of the generated cells, in reading order. */
export const REFS: readonly string[] = Array.from(
  { length: ROWS * COLS },
  (_, i) => `${'ABC'[i % COLS]}${Math.floor(i / COLS) + 1}`
);
const valueOf = (i: number) => 100 * (Math.floor(i / COLS) + 1) + (i % COLS) + 1;

/** The generated workbook. Each build gives the same bytes. */
export function clickWorkbook(): Uint8Array {
  const rows = Array.from({ length: ROWS }, (_, r) =>
    row(
      r + 1,
      Array.from({ length: COLS }, (_, i) => c(REFS[r * COLS + i]!, valueOf(r * COLS + i)))
    )
  );
  return buildXlsx({ sheets: [{ name: 'Data', headings: true, rows: rows.join('') }] });
}

/** The cells of `REFS` as one text. `change` gives the new text of a cell, empty when cleared. */
export const cellsText = (change: Readonly<Record<string, string>> = {}): string =>
  REFS.map((ref, i) => `${ref}=${change[ref] ?? valueOf(i)}`).join(' ');
const cleared = (...refs: string[]) => cellsText(Object.fromEntries(refs.map((r) => [r, ''])));

/** What a case observed, as plain values, from the baseline before the first press. */
export interface Observation {
  /** The `dblclick` events that the browser sent to the page. */
  readonly doubleClicks: number;
  /** Whether a paint took the grid canvas out of the document. */
  readonly canvasRemoved: boolean;
  /** The text of the cell editor after the gesture, or null when none is open. */
  readonly opened: string | null;
  /** The selection reference after the gesture, from the name box. */
  readonly selection: string;
  /** The refusal code after the gesture, or null. */
  readonly refusal: string | null;
  /** The work of the gesture and the keys together. */
  readonly revisionDelta: number;
  readonly changeEvents: number;
  readonly rejectionEvents: number;
  /** The saved cells after the keys, from an independent reader (`cellsText`). */
  readonly cells: string;
  /** Whether the saved bytes equal those before the first press. */
  readonly bytesSame: boolean;
}

/** One case. */
export interface ClickCase {
  readonly check: string;
  readonly flow: Flow;
  readonly state: ClickState;
  readonly control: Fault | null;
}

const EDITED: Observation = {
  doubleClicks: 1,
  canvasRemoved: false,
  opened: '202',
  selection: 'B2',
  refusal: null,
  revisionDelta: 1,
  changeEvents: 1,
  rejectionEvents: 0,
  cells: cellsText({ B2: '2027' }),
  bytesSame: false,
};
const selected = (selection: string, cells: string): Observation => ({
  ...EDITED,
  opened: null,
  selection,
  cells,
});
const EDITABLE: Readonly<Record<Flow, Observation>> = {
  edit: EDITED,
  drag: selected('B2:C4', cleared('B2', 'C2', 'B3', 'C3', 'B4', 'C4')),
  'drag-back': selected('B2', cleared('B2')),
  shift: selected('A1:C4', cleared(...REFS)),
  'two-cells': selected('C2', cleared('C2')),
  moved: { ...EDITED, opened: '302', selection: 'B3', cells: cellsText({ B3: '3027' }) },
  // The commit of the draft, then the edit of the tapped cell.
  tap: {
    ...EDITED,
    revisionDelta: 2,
    changeEvents: 2,
    cells: cellsText({ B2: '2027', B3: '55' }),
  },
  covered: { ...EDITED, opened: '302', selection: 'B3', cells: cellsText({ B3: '3027' }) },
  'covered-third': { ...EDITED, opened: '302', selection: 'B3', cells: cellsText({ B3: '7' }) },
  'covered-shift': selected('A1:B3', cellsText({ A1: '7' })),
  message: {
    ...selected('B3', cellsText()),
    doubleClicks: 0,
    revisionDelta: 0,
    changeEvents: 0,
    bytesSame: true,
  },
  'moved-third': { ...EDITED, opened: '302', selection: 'B3', cells: cellsText({ B3: '7' }) },
  released: { ...selected('B2', cleared('B2')), doubleClicks: 0 },
};

/**
 * The refusals of each flow in view mode: one for each double-click or third click that asks for an
 * edit, one for each typed character, and one for Delete. `message` leaves the grid.
 */
const REFUSALS: Readonly<Record<Flow, number>> = {
  edit: 2,
  drag: 1,
  'drag-back': 1,
  shift: 1,
  'two-cells': 1,
  moved: 2,
  tap: 4,
  covered: 2,
  'covered-third': 3,
  'covered-shift': 1,
  message: 0,
  'moved-third': 3,
  released: 1,
};

/** The expected observation of a case. In view mode, an edit is refused with `view-mode`. */
export function expectedOf(k: ClickCase): Observation {
  const editable = EDITABLE[k.flow];
  if (k.state === 'editable') return editable;
  return {
    ...editable,
    opened: null,
    refusal: editable.opened === null ? null : 'view-mode',
    revisionDelta: 0,
    changeEvents: 0,
    rejectionEvents: REFUSALS[k.flow],
    cells: cellsText(),
    bytesSame: true,
  };
}

/** With no editor open, the typed `7` starts a new entry, which replaces the value of B2. */
const REPLACED: Observation = { ...EDITED, opened: null, cells: cellsText({ B2: '7' }) };

/**
 * The exact observation that shows the fault of a control, written before the run:
 * - `absent-consumer`: a capture listener stops `dblclick`, so no editor opens.
 * - `canvas-removed`: each paint takes the canvas out and puts it back, so the browser sends no
 *   `dblclick` at all.
 * - `drag-opens`: `dblclick` opens the editor after a drag. Delete then edits the text of the
 *   editor, and the range keeps its values.
 * - `mode-kept`: the harness omits the switch to view mode, so the double-click edits.
 * - `moved-unanswered`: a capture listener stops `dblclick` after the grid moved. The second press
 *   keeps B2, and the typed `7` replaces its value: the loss that the `moved` flow prevents.
 * - `tap-unanswered`: a capture listener stops the `pointerdown` that the browser sent to the cell
 *   editor. The mouse events of the taps then put the caret after the draft, to the left of the
 *   tap, and the typed `7` goes into B3: the loss that the `tap` flow prevents.
 * - `covered-unanswered`: a capture listener stops `dblclick`. The typed `7` replaces B3.
 * - `covered-third-unanswered`: one stops the third `click`. The caret stays after the text.
 * - `focus-lost`: one stops `mousedown` on the message. The focus leaves the grid with the `7`.
 * - `series-kept`: one stops `pointerdown` on the message. Its first press then counts for the
 *   grid, which keeps the focus, and the `7` replaces B3.
 * - `moved-third-unanswered`: one stops the third `click`. The third press keeps B2.
 * - `capture-ignored`: one stops `lostpointercapture`. The drag goes on to C4.
 */
const FAULTS: Readonly<Record<Fault, Observation>> = {
  'absent-consumer': REPLACED,
  'canvas-removed': { ...REPLACED, doubleClicks: 0, canvasRemoved: true },
  'drag-opens': {
    ...EDITABLE.drag,
    opened: '202',
    revisionDelta: 0,
    changeEvents: 0,
    cells: cellsText(),
    bytesSame: true,
  },
  'mode-kept': EDITED,
  'moved-unanswered': REPLACED,
  'tap-unanswered': {
    ...EDITED,
    opened: '55',
    selection: 'B3',
    cells: cellsText({ B3: '557' }),
  },
  'covered-unanswered': selected('B3', cellsText({ B3: '7' })),
  'covered-third-unanswered': EDITABLE.covered,
  'focus-lost': {
    ...EDITABLE['covered-shift'],
    revisionDelta: 0,
    changeEvents: 0,
    cells: cellsText(),
    bytesSame: true,
  },
  'series-kept': { ...selected('B3', cellsText({ B3: '7' })), doubleClicks: 0 },
  'moved-third-unanswered': REPLACED,
  'capture-ignored': { ...EDITABLE.drag, doubleClicks: 0 },
};

/** The exact observation of a control's fault, or null for a route case. */
export function faultOf(k: ClickCase): Observation | null {
  return k.control ? FAULTS[k.control] : null;
}

/** The required cases: each flow in each state. */
export const ROUTE_CASES: readonly ClickCase[] = FLOWS.flatMap((flow) =>
  STATES.map((state) => ({ check: `${OWNER}.${flow}.${state}`, flow, state, control: null }))
);

const control = (fault: Fault, flow: Flow, state: ClickState = 'editable'): ClickCase => ({
  check: `${OWNER}.control.${fault}`,
  flow,
  state,
  control: fault,
});
/** The controls of each adapter, in run order. */
export const CONTROL_CASES: readonly ClickCase[] = [
  control('absent-consumer', 'edit'),
  control('canvas-removed', 'edit'),
  control('drag-opens', 'drag'),
  control('mode-kept', 'edit', 'read-only'),
  control('moved-unanswered', 'moved'),
  control('tap-unanswered', 'tap'),
  control('covered-unanswered', 'covered'),
  control('covered-third-unanswered', 'covered-third'),
  control('focus-lost', 'covered-shift'),
  control('series-kept', 'message'),
  control('moved-third-unanswered', 'moved-third'),
  control('capture-ignored', 'released'),
];

export const ALL_CASES: readonly ClickCase[] = [...ROUTE_CASES, ...CONTROL_CASES];

/** Whether the harness switches to view mode before the first press. */
export const toView = (k: ClickCase): boolean =>
  k.state === 'read-only' && k.control !== 'mode-kept';

/** SHA-256 over the workbook bytes and the input of one case of one adapter. */
export function inputDigest(adapter: ClickAdapter, k: ClickCase, bytes = clickWorkbook()): string {
  const input = JSON.stringify([
    adapter,
    k.state,
    k.check,
    k.flow,
    GESTURES[k.flow],
    toView(k) ? 'to-view' : 'stay',
    'open-edit',
    'select-A1',
    'paint-in-each-press',
    k.control ?? '-',
  ]);
  return createHash('sha256').update(bytes).update('\u0000').update(input).digest('hex');
}
