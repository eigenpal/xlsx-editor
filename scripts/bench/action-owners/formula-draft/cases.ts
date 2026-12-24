// The fixed checks of the live help of an open formula edit, with their expected observations.
// Every expected answer is written here before a run, from the documented behavior of
// `packages/core/src/editor/formula-draft.ts`, `formula-ink.ts` and `formula-menu.ts`:
//
// - A press, a drag or a tap on the grid writes a reference in the draft. The active cell, the
//   keyboard and the workbook stay as they are. A lost pointer puts the draft of the press back.
// - F4 changes the markers of the reference at the caret. Where the formula waits for a reference,
//   the arrows pick a cell. In the open list, they choose a function or a
//   name, Tab and Enter take the active one, and Escape closes the list or the drag.
// - F1 hides the help of the active function, and shows it again.
// - Control with an arrow key moves a picked reference to the edge of the stored data.
// - A key in a cell editor out of the window first shows its cell. A key that commits does no more.
//   F6 commits and gives the keyboard to the next region, or keeps a refused edit.
// - After Enter refuses an incomplete formula, an arrow key in the cell editor that picks no cell
//   moves the caret. It gives the reason no second time, and commits nothing before the text changes.
// - In view mode the field takes no text, so each input keeps the use that it has without a draft.
//
// `cost` is the work inside the events of the gesture: the store revisions, the full builds of a
// sheet index, and how many times over the layout reads the cells of the window. A hover and a
// choice read the draft and the painted grid only. An edit that opens paints the window once, and
// so does each change of the draft, as for typed text (`CellEditing.typeInBar`). No gesture reads
// the rows below the window: a core check holds the count at two sizes of the sheet.
//
// The workbook is a worksheet `S` of 80 rows (ECMA-376 Part 1, 18.3.1.73, `CT_Row`) with numbers
// in B and C, two stored formulas (`x:f`, `CT_CellFormula`, 18.3.1.40) in D1 and D5 and a text of
// two lines in A1, a worksheet `T`, and two defined names (`CT_DefinedName`, 18.2.5). The fixture builder gives the same bytes on every run.
//
// The `other-sheet` checks start an edit in the cell editor of D2, and show `T` for the next
// reference (`work-sheet-prefix`, Part 1, 18.17.2.3). The cell editor keeps the keyboard, and the
// formula bar shows its text, its caret, its marks and its function list (`formula-stand-in.ts`).
//
// `host-run.ts` runs the adapter checks, in child processes.

import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { Cut } from './cuts.ts';
import type { Watched } from './listeners.ts';
import { OFFER, OFFER_CORE } from './offer-cases.ts';
import {
  both,
  edits,
  FREE,
  HELP_GUARD,
  HELP_KEY,
  inCell,
  inDraft,
  inField,
  inInk,
  inMenu,
  other,
  painted,
  textMovement,
  type Expected,
  type Row,
} from './rows.ts';
import { RANGE_CHOICES, RANGE_READS } from './range-cases.ts';
import { REPEAT_GUARDS, REPEAT_KEYS } from './repeat-cases.ts';
import { HOSTS, type Host, type Runtime } from './subjects.ts';

/** The formulas of D1 and D5, and the text of A1: the second line starts at offset 3. */
export const STORED = '=SUM(B1:B2)*2';
export const TWO_REFERENCES = '=B1+C3*2';
export const TWO_LINES = 'ab\ncdef';
const ROWS = 80;
/** The rows of the large sheet of the size check. */
export const MANY_ROWS = 2000;

export function draftBook(count = ROWS): Uint8Array {
  const formula = (ref: string, text: string, value: number) =>
    `<c r="${ref}"><f>${text.slice(1)}</f><v>${value}</v></c>`;
  const cells = (r: number) => [
    ...(r === 1 ? [c('A1', TWO_LINES)] : []),
    c(`B${r}`, r),
    c(`C${r}`, r * 10),
    ...(r === 1 ? [formula('D1', STORED, 6)] : []),
    ...(r === 5 ? [formula('D5', TWO_REFERENCES, 61)] : []),
  ];
  const rows = Array.from({ length: count }, (_, i) => row(i + 1, cells(i + 1))).join('');
  return buildXlsx({
    sheets: [
      { name: 'S', headings: true, rows },
      { name: 'T', headings: true, rows: row(1, [c('A1', 1)]) },
    ],
    definedNames:
      '<definedName name="Unit">S!$B$1</definedName>' +
      '<definedName name="UnitCost">S!$C$1</definedName>',
  });
}

/** What a run depends on beside the source. */
export const runInput = () => ({ STORED, TWO_REFERENCES, TWO_LINES, ROWS, MANY_ROWS });

/**
 * The faults of the harness. Each one must change the outcome of the checks that name it:
 * - `deaf`: the listener of the check is never added, so its source hears nothing.
 * - `keep`: the listener of the check is never removed.
 * - `swap`: the check gets the input or the mode that gives the other answer. A read-only check
 *   runs in edit mode.
 * - `blind`: the facts show no cells, or a hidden row prevents a range suggestion.
 * - `cut`: the source lacks the one call that the check is about (`cuts.ts`).
 */
export const FAULTS = ['deaf', 'keep', 'swap', 'blind', 'cut'] as const;
export type Fault = (typeof FAULTS)[number];

export interface DraftCheck {
  readonly check: string;
  readonly runtime: Runtime;
  /** The key of the subject (`subjects.ts`). */
  readonly subject: string;
  readonly state: SubjectState;
  /** The body that runs the check, with its argument. */
  readonly body: string;
  readonly arg: string;
  /** The listener that the check counts and that `deaf` and `keep` act on. */
  readonly watched: Watched;
  /** The call that `cut` takes out of the source. */
  readonly cut?: Cut;
  readonly expected: Readonly<Record<string, unknown>>;
  readonly faults: readonly Fault[];
}

/** The cells with content in the window: A1, D1, D5, and B and C of its 19 rows. */
export const WINDOW_CELLS = 41;

/** The two references of D5 in the text, by the color of the strong outline, and no reference. */
const OVER = { over: ['0', '1', null], asks: 1 };

const GESTURES: readonly Row[] = [
  // A press in the selected reference of D1 replaces it. In view mode the grid selects.
  ...both(
    'press',
    'press.stored',
    inDraft('pointerdown'),
    {
      text: '=SUM(B2)*2',
      caret: [7, 7],
      cell: 'D1',
      focus: 'bar',
      reached: false,
      cost: painted(2),
    },
    { text: '2', cell: 'B2', focus: 'grid', reached: true, cost: FREE }
  ),
  edits('press', 'press.typed', inDraft('pointerdown'), {
    text: '=SUM(B2',
    caret: [7, 7],
    cell: 'D2',
    focus: 'bar',
    reached: false,
    cost: painted(1),
  }),
  ...both(
    'move',
    'move.drag',
    inDraft('pointermove'),
    { text: '=SUM(B2:C4)*2', caret: [10, 10], cell: 'D1', editing: true, cost: painted(3) },
    { text: '2', cell: 'B2:C4', editing: false, cost: FREE }
  ),
  // Ten moves inside one cell make its outline once.
  ...both(
    'move',
    'move.hover',
    inDraft('pointermove'),
    { hover: 1, made: [1, 0], text: STORED, editing: false, cost: FREE },
    { hover: 0, made: [0, 0], text: STORED, editing: false, cost: FREE }
  ),
  // After the release, a move with the button down belongs to no drag.
  ...both(
    'release',
    'release.ends',
    inDraft('pointerup'),
    { text: '=SUM(B2:C4)*2', cell: 'D1', cost: painted(3) },
    { text: '2', cell: 'B2:C4', cost: FREE }
  ),
  // A pointer that rests below the cells extends the reference step by step, until its release.
  edits('release', 'release.steps', inDraft('pointerup'), {
    first: '=SUM(B2:C',
    grew: true,
    still: true,
    cell: 'D1',
    writes: 0,
  }),
  // A touch points at its release, and a pan points nowhere.
  ...both(
    'release',
    'release.tap',
    inDraft('pointerup'),
    { panned: STORED, pressed: STORED, text: '=SUM(B3)*2', cell: 'D1' },
    { panned: STORED, pressed: STORED, text: '3', cell: 'B3' }
  ),
  ...both(
    'cancel',
    'lose.drag',
    inDraft('pointercancel'),
    { during: '=SUM(B2:C4)*2', other: '=SUM(B2:C4)*2', text: STORED, caret: [5, 10], cell: 'D1' },
    { during: '2', other: '2', text: '2', cell: 'B2:C4' },
    'pointercancel'
  ),
  ...both(
    'lost',
    'lose.drag',
    inDraft('lostpointercapture'),
    { during: '=SUM(B2:C4)*2', other: '=SUM(B2:C4)*2', text: STORED, caret: [5, 10], cell: 'D1' },
    { during: '2', other: '2', text: '2', cell: 'B2:C4' },
    'lostpointercapture'
  ),
  ...both(
    'leave',
    'leave.hover',
    inDraft('pointerleave'),
    { hover: [1, 0], text: STORED },
    { hover: [0, 0], text: STORED }
  ),
  ...both(
    'mousedown',
    'mousedown.keyboard',
    inDraft('mousedown'),
    { taken: true, focus: 'bar', text: '=SUM(B2)*2', cell: 'D1' },
    { taken: false, focus: 'grid', text: '2', cell: 'B2' }
  ),
  ...both(
    'double',
    'double.pick',
    inDraft('dblclick'),
    { taken: true, reached: false, text: '=SUM(B2)*2', cell: 'D1', focus: 'bar' },
    { taken: true, reached: true, text: '2', cell: 'B2', focus: 'grid' }
  ),
];

const hover = (editable: Expected, readOnly: Expected) =>
  both('row-hover', 'row.hover', inMenu('pointermove'), editable, readOnly);

/** The pointer over the marked text and over the function list. */
const OVERLAYS: readonly Row[] = [
  other('text-hover', 'away.hover', inInk('pointermove'), { over: [null, '0'] }),
  other('row-click', 'away.row', inMenu('click'), { text: '=SUMIF(', options: 0 }),
  // Ten moves of one frame read the boxes of the marks once. A stored formula has marks in view
  // mode too, so the listener decides both states.
  ...(['editable', 'read-only'] as const).flatMap((state): Row[] => [
    {
      subject: 'text-hover',
      state,
      name: 'reference',
      body: 'text.hover',
      watched: inInk('pointermove'),
      expected: { ...OVER, text: TWO_REFERENCES, editing: false, cost: FREE },
      faults: ['deaf'],
    },
    {
      subject: 'text-hover',
      state,
      name: 'mouse-only',
      body: 'text.touch',
      watched: inInk('pointermove'),
      expected: { over: [null, null, '1'] },
      faults: ['deaf'],
    },
  ]),
  // Cancel the incomplete formula before switching to view mode. The old rows must stay inactive.
  ...both(
    'row-click',
    'row.click',
    inMenu('click'),
    // The popup stays open for the arguments of the chosen function.
    { text: '=SUMIF(', caret: [7, 7], focus: 'bar', editing: true, options: 0, live: [1, 1] },
    { text: '', focus: 'grid', editing: false, options: 0, live: [1, 0] }
  ),
  ...both(
    'row-mousedown',
    'row.mousedown',
    inMenu('mousedown'),
    { taken: true, reached: false, focus: 'bar', open: true, live: 1 },
    { taken: false, reached: false, focus: 'grid', open: false, live: 0 }
  ),
  ...both(
    'row-press',
    'row.press',
    inMenu('pointerdown'),
    { reached: false, text: '=su', cell: 'D2', open: true, live: 1 },
    { reached: false, text: '', cell: 'D2', open: false, live: 0 }
  ),
  // The pointer marks a row. The keyboard keeps its choice. Check the index, name and example.
  ...hover(
    {
      chosen: ['SUM', 'SUM', 'SUBSTITUTE', 'SUBSTITUTE', 'SUBSTITUTE'],
      hovered: [-1, 2, 2, 2, 0],
      open: true,
      cost: FREE,
    },
    { chosen: Array(5).fill(null), hovered: Array(5).fill(-1), open: false, cost: FREE }
  ),
  ...hover(
    { marked: [null, 'SUMIFS', 'SUMIFS', 'SUMIFS', 'SUM'], open: true },
    { marked: Array(5).fill(null), open: false }
  ).map((r) => ({ ...r, name: 'names' })),
  // Moving over the same row after a key shows its example again.
  ...hover(
    { examples: ['SUM', 'SUMIFS', 'SUBSTITUTE', 'SUMIFS', 'SUM'], open: true },
    { examples: Array(5).fill(null), open: false }
  ).map((r) => ({ ...r, name: 'examples' })),
  // The mark stays while the pointer goes from a row to another part of the list, and clears when it
  // leaves the list. The choice of the keyboard stays: the arrow moves it, and Enter takes it.
  ...both(
    'row-leave',
    'row.leave',
    inMenu('pointerleave'),
    {
      chosen: ['SUM', 'SUM', 'SUM', 'SUM', 'SUMIF'],
      hovered: [-1, 2, 2, -1, -1],
      cost: FREE,
      text: '=SUMIF(',
      caret: [7, 7],
      focus: 'bar',
      editing: true,
    },
    {
      chosen: [null, null, null, null, null],
      hovered: [-1, -1, -1, -1, -1],
      cost: FREE,
      text: '',
      focus: 'grid',
      editing: false,
    }
  ),
];

/** The checks of one key on the open function list, or in view mode on an empty field. */
const listKey = (
  subject: string,
  arg: string,
  editable: Expected,
  readOnly: Expected,
  body = 'key.list'
): Row[] => both(subject, body, inField('keydown'), editable, readOnly, arg);

/** The choice of the open list: before and after Escape, at the caret again, and after a letter. */
const DISMISSED = {
  lists: ['SUM', 'closed', 'closed', 'SUM'],
  texts: ['=su', '=su', '=sum'],
  editing: true,
  writes: 0,
};
const CUT_DISMISS = { cut: 'dismiss', faults: ['deaf', 'swap', 'cut'] } as const;
const TO_BAR = { taken: true, reached: false, focus: 'bar' };
const TO_GRID = { taken: true, reached: false, focus: 'grid' };
const KEPT = { shown: true, open: false, text: '=SUM(', editing: true, taken: true, cost: FREE };
const NO_LIST = { options: 0, chosen: null, text: '' };
const KEYS: readonly Row[] = [
  ...(
    [
      ['arrow-down', 'ArrowDown', { chosen: 'SUMIF' }],
      ['arrow-up', 'ArrowUp', { chosen: 'SUBSTITUTE' }],
      ['page-down', 'PageDown', { chosen: 'SUBSTITUTE' }],
      ['page-up', 'ArrowDown,PageUp', { chosen: 'SUM', previous: 'SUMIF' }],
    ] as const
  ).flatMap(([subject, key, choice]) => [
    ...listKey(
      `${subject}-take`,
      key,
      { taken: true, reached: false, text: '=su', cell: 'D2' },
      { taken: false, reached: true, text: '', cell: 'D2' }
    ),
    ...listKey(
      `${subject}-step`,
      key,
      { ...choice, text: '=su', editing: true, cost: FREE },
      { chosen: null, text: '', editing: false, cost: FREE }
    ),
  ]),
  ...listKey(
    'enter-take',
    'Enter',
    { taken: true, reached: false, focus: 'bar' },
    { taken: true, reached: true, focus: 'grid' }
  ),
  // Enter takes the highlighted function, with no arrow key before it and after one.
  ...listKey(
    'enter-accept',
    'Enter',
    { text: '=SUM(', caret: [5, 5], options: 0, editing: true, cell: 'D2', cost: painted(1) },
    { ...NO_LIST, editing: false, cell: 'D3', cost: FREE }
  ),
  {
    ...edits(
      'enter-accept',
      'key.list',
      inField('keydown'),
      { text: '=SUMIF(', caret: [7, 7], options: 0, editing: true, cell: 'D2', cost: painted(1) },
      'ArrowDown,Enter'
    ),
    name: 'after-arrow',
  },
  other(
    'enter-accept',
    'away.list',
    inField('keydown'),
    { text: '=SUMIF(', options: 0 },
    'ArrowDown,Enter'
  ),
  // F4 changes the reference to the other sheet, and that sheet stays.
  other(
    'f4',
    'away.pick',
    inField('keydown'),
    {
      seen: [
        ['=T!A1', 1],
        ['=T!$A$1', 1],
      ],
      writes: 0,
    },
    'F4'
  ),
  // A complete defined name is a value, so Enter commits it. `swap` types a part of the name.
  {
    ...edits(
      'enter-accept',
      'key.name',
      inField('keydown'),
      { chosen: 'Unit', draft: null, cell: 'D3', writes: 1 },
      'Enter'
    ),
    faults: ['swap'],
  },
  ...listKey(
    'tab-take',
    'Tab',
    { taken: true, reached: false, focus: 'bar' },
    { taken: true, reached: true, focus: 'grid' }
  ),
  ...listKey(
    'tab-accept',
    'Tab',
    { text: '=SUM(', caret: [5, 5], options: 0, editing: true, cell: 'D2', cost: painted(1) },
    { ...NO_LIST, editing: false, cell: 'E2', cost: FREE }
  ),
  ...listKey('escape-list-take', 'Escape', TO_BAR, TO_GRID),
  ...listKey(
    'escape-list-close',
    'Escape',
    { options: 0, chosen: null, text: '=su', editing: true, cell: 'D2', cost: FREE },
    { ...NO_LIST, editing: false, cell: 'D2', cost: FREE }
  ),
  // Escape keeps the list closed for its text while the caret reports its place again, and the next
  // letter opens the list. `swap` holds Shift, which is another key.
  ...both(
    'escape-list-dismiss',
    'dismiss.bar',
    inField('keydown'),
    { ...DISMISSED, sheet: 0, focus: 'bar' },
    { lists: Array(4).fill('closed'), texts: ['', '', ''], editing: false, writes: 0 }
  ).map((r) => (r.state === 'editable' ? { ...r, ...CUT_DISMISS } : r)),
  // The cell editor does the same while the other sheet shows, and that sheet stays.
  {
    ...other('escape-list-dismiss', 'dismiss.away', inField('keydown'), DISMISSED),
    ...CUT_DISMISS,
  },
  edits('escape-list-close', 'key.hint', inField('keydown'), KEPT),
  {
    ...edits(
      'tab-accept',
      'key.name',
      inField('keydown'),
      { chosen: 'Unit', draft: '=Unit', cell: 'D2', writes: 0 },
      'Tab'
    ),
  },
  // The repeats of the Escape that closed the list keep the edit. In view mode the first Escape
  // gives the grid the keyboard, which has no use for the next one.
  ...listKey(
    'escape-held',
    'Escape,Escape*',
    { taken: true, reached: false, text: '=su', editing: true, focus: 'bar' },
    { taken: false, reached: true, text: '', editing: false, focus: 'grid' }
  ),
  ...listKey('escape-drag-take', 'Escape', TO_BAR, TO_GRID, 'key.drag'),
  ...listKey(
    'escape-drag-hint',
    'Escape',
    { during: '=SUM(B2:C4', text: '=SUM(', open: false, editing: true },
    { cell: 'B2:C4', editing: false },
    'key.resume'
  ),
  ...listKey(
    'escape-drag-back',
    'Escape',
    { during: '=SUM(B2:C4)*2', text: STORED, caret: [5, 10], editing: true, cell: 'D1' },
    { during: '2', text: '2', editing: false, cell: 'B2:C4' },
    'key.drag'
  ),
  ...listKey(
    'f4',
    'F4',
    {
      taken: true,
      reached: false,
      texts: ['=SUM($B$1:$B$2)*2', '=SUM(B$1:B$2)*2', '=SUM($B1:$B2)*2', STORED],
      cost: painted(5),
    },
    { taken: false, reached: true, texts: [STORED, STORED, STORED, STORED], cost: FREE },
    'key.markers'
  ),
  ...HELP_KEY,
  // The arrow keys pick a cell and move it. After F2 they leave the next key to the caret.
  ...listKey(
    'pick-keys',
    'ArrowLeft,ArrowDown,F2,ArrowDown',
    {
      sent: [
        [true, '=SUM(C2'],
        [true, '=SUM(C3'],
        [true, '=SUM(C3'],
        [false, '=SUM(C3'],
      ],
      editing: true,
      focus: 'bar',
      cell: 'D2',
      cost: painted(2),
    },
    { sent: Array(4).fill([false, '']), editing: false, focus: 'bar', cell: 'D2', cost: FREE },
    'key.pick'
  ),
];

/** The bindings that name no event in the source. */
const DYNAMIC: readonly Row[] = (
  [
    ...['pointerleave', 'pointercancel'].map((arg) => ({
      subject: 'text-follow',
      name: arg,
      body: 'text.leave',
      arg,
      watched: inInk(arg),
      expected: { over: ['1', null] },
      faults: ['deaf'] as const,
    })),
    ...textMovement('scroll'),
    ...textMovement('resize'),
    // Many events of one frame place the list as often as one event does.
    ...['resize', 'scroll'].map((arg) => ({
      subject: 'list-follow',
      name: arg,
      body: 'list.follow',
      arg,
      watched: inMenu(arg),
      expected: { tops: ['124px', '224px', '324px'], burst: 'one', live: [1, 0] },
      faults: ['deaf', 'keep'] as const,
    })),
  ] as readonly Omit<Row, 'state'>[]
).map((r) => ({ ...r, state: 'active' }));

/**
 * The keys that the cell editor and the draft take in a guard, so the source names no key for the
 * call. Each check has three faults: the listener, an input that the same guard answers in the other
 * way (`swap`), and the source without the one call of its subject (`cut`). The handler holds the
 * calls of more than one subject, so only the cut tells that the check observes its own.
 */
const GUARDS: readonly Row[] = (
  [
    // A modifier key alone shows nothing, and the next key does. The letter stays with the field.
    // `swap` holds another modifier key in place of the letter.
    {
      subject: 'cell-show',
      name: 'letter',
      body: 'cell.show',
      arg: 'x',
      watched: inCell('keydown'),
      cut: 'reveal',
      expected: { away: [true, true, false], taken: false, draft: '12', cell: 'D60', writes: 0 },
    },
    // F6 commits with no move, and the adapter gives the keyboard to the formula bar. `swap` adds
    // Alt, which is another key.
    {
      subject: 'cell-guards',
      name: 'f6-commits',
      body: 'cell.region',
      arg: '12',
      watched: inCell('keydown'),
      cut: 'f6Commit',
      expected: { draft: null, cell: 'D2', region: 'bar', writes: 1 },
    },
    // A refused commit keeps the edit and the key. `swap` types a value, which commits.
    {
      subject: 'cell-guards',
      name: 'f6-refused',
      body: 'cell.region',
      arg: '=B1+',
      watched: inCell('keydown'),
      cut: 'f6Refusal',
      expected: { draft: '=B1+', cell: 'D2', region: 'grid', writes: 0 },
    },
    // Out of the window, the first key that commits only shows the text. `swap` leaves the cell in
    // the window, so the first key commits.
    ...['Enter', 'Tab', 'ArrowDown'].map((arg) => ({
      subject: 'cell-guards',
      name: `hold-${arg.toLowerCase()}`,
      body: 'cell.hold',
      arg,
      watched: inCell('keydown'),
      cut: 'hold' as const,
      expected: {
        first: [true, '12', 'D60', 0],
        next: [true, null, arg === 'Tab' ? 'E60' : 'D61', 1],
        away: [true, false],
      },
    })),
    // An arrow key commits an edit that started by typing. `swap` sends F2 first.
    {
      subject: 'cell-arrow',
      name: 'arrow-commits',
      body: 'cell.arrow',
      arg: 'ArrowRight',
      watched: inCell('keydown'),
      cut: 'arrowCommit',
      expected: { sent: [[true, null]], cell: 'E2', writes: 1 },
    },
    // After F2 the key moves the caret, and after F2 again it commits. `swap` sends one more F2.
    {
      subject: 'cell-guards',
      name: 'arrow-after-f2',
      body: 'cell.arrow',
      arg: 'F2,ArrowRight,F2,ArrowRight',
      watched: inCell('keydown'),
      cut: 'arrowMode',
      expected: {
        sent: [
          [true, '12'],
          [false, '12'],
          [true, '12'],
          [true, null],
        ],
        cell: 'E2',
        writes: 1,
      },
    },
    // After a pick, the first key shows the cell of the edit and then does its work. `swap` sends a
    // modifier key, which shows nothing.
    {
      subject: 'shown-pick',
      name: 'enter-commits',
      body: 'pick.away',
      arg: 'Enter',
      watched: inField('keydown'),
      cut: 'showPicked',
      expected: { away: true, picked: '=B1+B2', draft: null, cell: 'D61', writes: 1 },
    },
    {
      subject: 'shown-pick',
      name: 'f4-changes',
      body: 'pick.away',
      arg: 'F4',
      watched: inField('keydown'),
      cut: 'showPicked',
      expected: { away: true, picked: '=B1+B2', draft: '=B1+$B$2', cell: 'D60', writes: 0 },
    },
    // The browser takes the undo of the typed text. The next one would change another field, so the
    // draft takes it. `swap` leaves the typed text, which the browser can still undo.
    {
      subject: 'draft-guards',
      name: 'undo-stop',
      body: 'undo.stop',
      watched: inField('keydown'),
      cut: 'stepHistory',
      expected: { taken: [false, true], text: '', editing: true, focus: 'bar', cost: FREE },
    },
    // The history keys take a picked reference out and put it back. `swap` holds no Control.
    {
      subject: 'draft-guards',
      name: 'undo-pick',
      body: 'draft.undo',
      watched: inField('keydown'),
      cut: 'stepHistory',
      expected: {
        sent: [
          [true, '=SUM('],
          [true, '=SUM(B2'],
        ],
        picked: '=SUM(B2',
        writes: 0,
      },
    },
    // In the cell editor, an arrow key picks where the formula waits for a reference. `swap` types
    // a complete formula, which the same key commits.
    {
      subject: 'draft-guards',
      name: 'cell-pick',
      body: 'draft.pick',
      arg: '=SUM(',
      watched: inField('keydown'),
      cut: 'pickArrow',
      expected: {
        sent: [
          [true, '=SUM(C2'],
          [true, '=SUM(C2:C3'],
        ],
        cell: 'D2',
        writes: 0,
      },
    },
    // Left in the open list moves the caret and commits nothing. `swap` closes the list first, so
    // the key commits as in any typed edit.
    {
      subject: 'list-caret',
      name: 'arrow-left',
      body: 'draft.list',
      arg: 'ArrowLeft',
      watched: inField('keydown'),
      cut: 'keepCaret',
      expected: {
        listed: true,
        taken: false,
        draft: '=su',
        refusal: 'none',
        cell: 'D2',
        writes: 0,
      },
    },
    // `ROUND` needs `number-digits` (Part 1, 18.17.7.278), so Enter refuses the formula. Each Left
    // then moves the caret and keeps that refusal. `swap` types the digits, so Left commits.
    {
      subject: 'list-caret',
      name: 'refused-left',
      body: 'refused.caret',
      arg: '=ROUND(G5)',
      watched: inField('keydown'),
      cut: 'keepCaret',
      expected: {
        walked: [
          [false, 9, 9],
          [false, 8, 8],
        ],
        draft: '=ROUND(G5)',
        kept: 'formula-syntax',
        cell: 'D2',
        focus: 'cell',
        writes: 0,
      },
    },
    // Up and Down try no commit of the refused text either. `swap` presses no Enter, so Up tries the
    // first commit and gives the reason.
    {
      subject: 'draft-guards',
      name: 'refused-up',
      body: 'refused.keys',
      arg: '=ROUND(G5)',
      watched: inField('keydown'),
      cut: 'stops',
      expected: {
        sent: [
          [false, '=ROUND(G5)'],
          [false, '=ROUND(G5)'],
        ],
        kept: 'formula-syntax',
        cell: 'D2',
        focus: 'cell',
        writes: 0,
      },
    },
    HELP_GUARD,
    // F4 with no reference at the caret stays with the browser. `swap` starts with one.
    {
      subject: 'draft-guards',
      name: 'f4-reference',
      body: 'draft.markers',
      arg: '=1+',
      watched: inField('keydown'),
      cut: 'markers',
      expected: {
        sent: [
          [false, '=1+'],
          [true, '=1+$B$2'],
        ],
        writes: 0,
      },
    },
    // A key after a pick on the other sheet keeps that sheet. Enter then writes the changed formula
    // in D2 of the first sheet, and shows that sheet. `swap` sends a modifier key in place of F4.
    {
      subject: 'draft-guards',
      name: 'other-sheet',
      body: 'away.pick',
      arg: 'F4,Enter',
      watched: inField('keydown'),
      cut: 'markers',
      expected: {
        seen: [
          ['=T!A1', 1],
          ['=T!$A$1', 1],
          [null, 0],
        ],
        stored: '=T!$A$1',
        writes: 1,
        focus: 'grid',
        standsIn: false,
      },
    },
    // F4 with the edited cell out of the window only shows it. `swap` leaves it in the window.
    {
      subject: 'draft-guards',
      name: 'f4-unseen',
      body: 'draft.unseen',
      arg: '=B1',
      watched: inField('keydown'),
      cut: 'unseen',
      expected: {
        away: [true, false],
        sent: [
          [false, '=B1'],
          [true, '=$B$1'],
        ],
        writes: 0,
      },
    },
  ] as readonly Omit<Row, 'state' | 'faults'>[]
).map((r) => ({ ...r, state: 'active', faults: ['deaf', 'swap', 'cut'] }));

/** The caret listener of the Vue formula bar. */
const BAR_CARET: readonly Row[] = (
  [
    ['active', 'follows', { live: 1, heard: 1, top: 20 }, ['deaf']],
    ['inactive', 'no-keyboard', { live: 1, heard: 1, top: 7 }, ['deaf', 'swap']],
    ['reopened', 'again', { live: 1, heard: 1, top: 20 }, ['deaf', 'keep']],
    ['disposed', 'removed', { live: 0, heard: 0, top: 7 }, ['keep']],
  ] as const
).map(([state, name, expected, faults]) => ({
  subject: 'bar-caret',
  state,
  name,
  body: `caret.${state}`,
  watched: { type: 'selectionchange', from: 'FormulaBar.tsx' },
  expected,
  faults,
}));

const checkOf = (runtime: Runtime, r: Row): DraftCheck => ({
  check: `formula-draft.${runtime}.${r.subject}.${r.state}.${r.name}`,
  runtime,
  subject: r.subject,
  state: r.state,
  body: r.body,
  arg: r.arg ?? '',
  watched: r.watched,
  ...(r.cut ? { cut: r.cut } : {}),
  expected: r.expected,
  faults: r.faults,
});

/** The checks of one adapter host. */
export const hostChecks = (host: Host): DraftCheck[] =>
  [
    ...GESTURES,
    ...OVERLAYS,
    ...KEYS,
    ...REPEAT_KEYS,
    ...DYNAMIC,
    ...GUARDS,
    ...OFFER,
    ...REPEAT_GUARDS,
    ...RANGE_CHOICES,
    ...(host === 'vue' ? BAR_CARET : []),
  ].map((r) => checkOf(host, r));

const NOTICE: Watched = { type: 'subscribe', from: 'formula-draft.ts' };
const CARET = inField('selectionchange');
const MARKS = inInk('scroll');
const LIST = inMenu('resize');
const SHEET: Watched = { type: '', from: '' };
/** The checks of a reader act on what it reads, not on a listener. */
const READS: Watched = { type: '', from: '' };

/**
 * The core checks. `live` counts the listeners of the watched kind: `selectionchange` has one for
 * the cell editor and one for the formula bar, and each of the others has one.
 */
const CORE: readonly Row[] = (
  [
    ['caret', 'active', 'follows', CARET, { marks: ['B1', 'C3'], live: 2, cost: FREE }, ['deaf']],
    ['caret', 'inactive', 'no-keyboard', CARET, { marks: [], live: 2, cost: FREE }, ['swap']],
    ['caret', 'reopened', 'field', CARET, { marks: ['B1', 'C3'], live: 2 }, ['deaf', 'keep']],
    ['caret', 'disposed', 'editor', CARET, { live: [2, 0], heard: 0, marks: 0 }, ['keep']],
    // The bar shows the caret of the cell editor while the other sheet shows.
    [
      'caret',
      'active',
      'other-sheet',
      CARET,
      { carets: [2, 4], standsIn: true, live: 2, cost: FREE },
      ['deaf'],
    ],
    [
      'notice',
      'active',
      'follows',
      NOTICE,
      { outlines: [1, 2], live: 1, cost: painted(1) },
      ['deaf'],
    ],
    // One drag step and its paint, on 80 and on 2,000 rows. `swap` makes the second window twice
    // as high: the count follows the cells that show.
    ['notice', 'active', 'any-size', NOTICE, { windows: [2, 2], indexBuilds: 0 }, ['swap']],
    [
      'notice',
      'inactive',
      'value',
      NOTICE,
      { outlines: [0, 0], live: 1, cost: painted(1) },
      ['swap'],
    ],
    ['notice', 'reopened', 'surface', NOTICE, { outlines: [1, 2], live: 1 }, ['deaf', 'keep']],
    ['notice', 'disposed', 'surface', NOTICE, { live: [1, 0], outlines: 0 }, ['keep']],
    ['marks', 'active', 'follows', MARKS, { moved: -30, live: 1, cost: FREE }, ['deaf']],
    ['marks', 'inactive', 'value', MARKS, { moved: null, live: 0, cost: FREE }, ['swap']],
    ['marks', 'reopened', 'edit', MARKS, { moved: -30, live: 1 }, ['deaf', 'keep']],
    ['marks', 'disposed', 'editor', MARKS, { live: [1, 0], heard: 0, layers: 0 }, ['keep']],
    ['list', 'active', 'follows', LIST, { moved: 100, live: 1, cost: FREE }, ['deaf']],
    ['list', 'inactive', 'value', LIST, { moved: null, live: 0, cost: FREE }, ['swap']],
    ['list', 'reopened', 'edit', LIST, { moved: 100, live: 1 }, ['deaf', 'keep']],
    ['list', 'disposed', 'editor', LIST, { live: [1, 0], heard: 0, layers: 0 }, ['keep']],
    // Left picks C2. Control with Down goes to the last row with data, and with Left to column B: A80
    // is empty. Each key reads one line of the facts, and builds no index. `blind` finds no data.
    [
      'edge-facts',
      'active',
      'data-edge',
      READS,
      {
        texts: ['=SUM(C2', '=SUM(C80', '=SUM(B80'],
        reads: [[], ['column C'], ['row 80']],
        writes: 0,
        indexBuilds: 0,
      },
      ['blind'],
    ],
    // The same keys before and after a commit in C81. The second edge is the new cell, from the
    // facts of the new revision only. `swap` commits in C83, past a gap, so the edge stays at C80:
    // the answer of a reader that keeps the old index.
    [
      'edge-index',
      'active',
      'new-revision',
      READS,
      { edges: ['=SUM(C80', '=SUM(C81'], reads: [1, 0, 1], indexBuilds: 0 },
      ['swap', 'blind'],
    ],
    // With no formula bar to show it, a started reference stays a draft on its sheet. A complete
    // formula commits, and the other sheet shows.
    [
      'sheet',
      'editable',
      'started-reference',
      SHEET,
      { shown: false, sheet: 0, draft: '=', refusal: 'formula-syntax', writes: 0 },
      ['swap'],
    ],
    // A formula bar shows the draft of a started reference, so the other sheet shows for it. `swap`
    // takes the bar away.
    [
      'sheet',
      'editable',
      'other-sheet',
      SHEET,
      { shown: true, sheet: 1, draft: '=', refusal: null, writes: 0 },
      ['swap'],
    ],
    [
      'sheet',
      'editable',
      'complete-formula',
      SHEET,
      { shown: true, sheet: 1, draft: null, refusal: null, writes: 1 },
      ['swap'],
    ],
  ] as const
).map(([subject, state, name, watched, expected, faults]) => ({
  subject,
  state,
  name,
  body:
    subject === 'sheet'
      ? 'sheet.change'
      : name === 'any-size' || name === 'other-sheet'
        ? name
        : `${subject}.${state}`,
  arg: name,
  watched,
  expected,
  faults,
}));

export const coreChecks = (): DraftCheck[] =>
  [...CORE, ...OFFER_CORE, ...RANGE_READS].map((r) => checkOf('core', r));

/** Every check, for the tests. */
export const allChecks = (): DraftCheck[] => [...coreChecks(), ...HOSTS.flatMap(hostChecks)];
