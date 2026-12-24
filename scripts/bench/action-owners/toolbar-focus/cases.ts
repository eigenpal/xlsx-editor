// The fixed checks of the keyboard return of the toolbar, with their expected observations. Every
// expected answer is written here before a run, from the documented behavior of the toolbar
// (`docs/site/content/customization/toolbar.mdx` and `packages/react/docs/toolbar-and-keyboard.md`):
// a font, a color or a number format that the user applies in the "More" panel closes the panel,
// and the next key edits the active cell. A command keeps the panel open. Escape closes the list
// first, then the panel. A cancel of the number format dialog that the keyboard opened gives the
// focus back to the list and keeps the panel, and an Apply always goes to the active cell. A press
// on the toolbar that closes a menu with the focus in it gives the focus to the grid. After the
// close, the menu takes no press, no key and no focus move. A second press on the button of a popup
// that holds the focus does the same. The button of a list in the panel takes the focus itself.
// A keyboard close leaves the focus on the button of a list, a menu or a dialog. The next press on
// a bar gives it to the grid. A press or a hover on another menu of the menu bar moves it there.
//
// In view mode, a part that writes the workbook is disabled. Its popup is closed, so two checks
// cover a press inside a popup: the mode changes while the popup is open and the popup goes
// (`closes`), and the press comes in the same turn as the change, before the popup can go (`late`).
//
// The workbook is one worksheet `S` (ECMA-376 Part 1, 18.2.19, `CT_Sheet`) with one row
// (18.3.1.73, `CT_Row`) of stored values (18.3.1.4, `CT_Cell`), built by the repository's fixture
// builder: the same bytes on every run. The active cell is A2, which is empty, unless a check
// names another.
//
// A view is `<open layers> <focus>`: the layers `more`, `list`, `colors`, `menu`, `menubar` for an
// open menu of the menu bar, and `dialog`, or `closed`, and the focus on `grid`, `editor` for the
// open cell edit, `code` for the field of the dialog, `hex`, `option`, a slot, `more-button`,
// `menu-trigger`, or `other`.

import type { SubjectState } from '../../action-inventory/index.ts';
import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { SubmenuCheck } from '../submenu/cases.ts';
import { HOSTS, type Host } from '../submenu/subjects.ts';
import type { Fault } from './faults.ts';

/**
 * `panel`: a bar with no room, so every group is in the "More" panel. `bar`: every group is in the
 * bar. `dialogButton`: as `bar`, with no number format list, so a button opens the dialog.
 * `menubar`: as `bar`, with the menu bar above it.
 */
export type Layout = 'panel' | 'bar' | 'dialogButton' | 'menubar';

/** The key that a user types after a choice. */
export const TYPED = '7';
export const DRAFT = 'draft';
/** A formula that does not read: the commit of the open cell edit is refused. */
export const UNREADABLE = '=SUM((';
export const CODE = '0.000';
/** A number format code with an open quotation mark. */
export const BAD_CODE = '"';
export const SWATCH = '0070C0';
export const HEX = '12AB34';
/** The first color of the fill color button. */
export const YELLOW = 'FFFF00';
/**
 * The name of the built-in format 14 (ECMA-376 Part 1, 18.8.30, `CT_NumFmt`) in the list, and the
 * value of the `number.format` slot for it and for a cell with no format of its own.
 */
export const DATE = { label: 'Short date', value: 'shortDate' } as const;
export const NO_FORMAT = 'general';

export function focusBook(): Uint8Array {
  return buildXlsx({ sheets: [{ name: 'S', rows: row(1, [c('A1', 1), c('B1', 2)]) }] });
}

/** What a run depends on beside the source. */
export const runInput = () => ({
  TYPED,
  DRAFT,
  UNREADABLE,
  CODE,
  BAD_CODE,
  SWATCH,
  HEX,
  YELLOW,
  DATE,
  NO_FORMAT,
});

export interface FocusCheck extends SubmenuCheck<Fault> {
  readonly layout: Layout;
}
type Row = Omit<FocusCheck, 'check' | 'runtime' | 'subject'>;

/** The next key edits the active cell: its reference and its text. */
const typedIn = (cell: string) => `${cell}=${TYPED}`;
const DONE = { at: 'closed grid', edits: 1, next: typedIn('A2') };
/** A press on a disabled part of the panel: a reason to read, and nothing else. */
const REFUSED = { edits: 0, reason: true, refusal: null };

/** The parts inside a popup, with the layers that show while the popup is open. */
const INSIDE: Readonly<Record<string, readonly [layout: Layout, open: string, closed: string]>> = {
  swatch: ['panel', 'more+colors grid', 'more grid'],
  clear: ['panel', 'more+colors grid', 'more grid'],
  hex: ['panel', 'more+colors hex', 'more'],
  list: ['panel', 'more+list grid', 'more grid'],
  menu: ['bar', 'menu grid', 'closed grid'],
  more: ['panel', 'more+list grid', 'more grid'],
};

/** View mode comes while the popup of a part is open. */
const inView = (part: string): Row[] => {
  const [layout, open, closed] = INSIDE[part]!;
  return [
    {
      state: 'read-only',
      layout,
      body: 'part.closes',
      arg: part,
      // The layers alone: the field of the colors held the focus, and it left with its popup.
      expected: {
        layers: [open, closed, closed].map((view) => view.split(' ')[0]),
        shown: false,
        edits: 0,
      },
      faults: ['anyState', 'modeKept'],
    },
    {
      state: 'read-only',
      layout,
      body: 'part.late',
      arg: part,
      expected: { pressed: true, changed: false, dialog: false, edits: 0 },
      faults: ['modeKept'],
    },
  ];
};

/** A second press on the button of a popup that holds the focus, and a press in view mode. */
const button = (layout: Layout, part: string): Row[] => [
  {
    state: 'editable',
    layout,
    body: 'trigger.closes',
    arg: part,
    expected: { ...DONE, inside: true, edits: 0 },
    faults: ['triggerKeepsFocus'],
  },
  {
    state: 'read-only',
    layout,
    body: 'trigger.refused',
    arg: part,
    expected: { ...REFUSED, at: 'closed grid' },
    faults: ['anyState'],
  },
];

const CHECKS: Readonly<Record<string, readonly Row[]>> = {
  moreButton: [
    button('panel', 'more')[0]!,
    {
      // The panel opens in view mode too, and no key edits a cell.
      state: 'read-only',
      layout: 'panel',
      body: 'trigger.view',
      arg: 'more',
      expected: { inside: true, at: 'closed grid', edits: 0, next: null },
      faults: ['triggerKeepsFocus'],
    },
  ],
  listButton: [
    ...button('bar', 'list'),
    {
      state: 'editable',
      layout: 'panel',
      body: 'trigger.nested',
      expected: { views: ['more+list option', 'more number.format', 'closed grid'], edits: 0 },
      faults: ['triggerKeepsFocus'],
    },
  ],
  colorButton: button('bar', 'colors'),
  menuButton: button('bar', 'menu'),
  // A press on a bar with the focus on one of its buttons, which a keyboard close left there.
  toolbarPress: [
    {
      state: 'editable',
      layout: 'bar',
      body: 'bar.list',
      expected: {
        views: ['list option', 'closed number.format', 'closed grid'],
        active: true,
        edits: 1,
        next: typedIn('A2'),
      },
      faults: ['barKeepsFocus'],
    },
    {
      state: 'editable',
      layout: 'dialogButton',
      body: 'bar.dialog',
      expected: {
        views: ['dialog code', 'closed number.custom', 'closed grid'],
        active: true,
        edits: 1,
        next: typedIn('A2'),
      },
      faults: ['barKeepsFocus'],
    },
    {
      // In the "More" panel, which stays open, the focus stays too.
      state: 'editable',
      layout: 'panel',
      body: 'bar.panel',
      expected: { views: ['more number.format', 'more number.format'], edits: 1 },
      faults: ['barTakesPopup'],
    },
    {
      state: 'read-only',
      layout: 'bar',
      body: 'bar.view',
      expected: {
        views: ['closed number.format', 'closed grid'],
        zoomed: true,
        edits: 0,
        next: null,
      },
      faults: ['barKeepsFocus'],
    },
  ],
  menubarPress: [
    {
      // From the toolbar, a press opens the menu and a second press closes it.
      state: 'editable',
      layout: 'menubar',
      body: 'menupress.opens',
      expected: {
        views: ['closed number.format', 'menubar grid', 'closed grid'],
        edits: 0,
        next: typedIn('A2'),
      },
      faults: ['barKeepsFocus'],
    },
    {
      state: 'read-only',
      layout: 'menubar',
      body: 'menupress.view',
      expected: {
        views: ['closed number.format', 'menubar grid', 'closed grid'],
        edits: 0,
        next: null,
      },
      faults: ['barKeepsFocus'],
    },
  ],
  menubarButton: [
    {
      state: 'editable',
      layout: 'menubar',
      body: 'menubutton.closes',
      expected: {
        views: ['menubar history.undo', 'closed grid'],
        edits: 0,
        next: typedIn('A2'),
      },
      faults: ['menuButtonKeepsFocus'],
    },
    {
      // The focus is on another menu of the bar, and no menu is open.
      state: 'editable',
      layout: 'menubar',
      body: 'menubutton.follows',
      expected: {
        views: ['closed other', 'menubar menu-trigger', 'closed grid'],
        edits: 0,
        next: typedIn('A2'),
      },
      faults: ['menuButtonKeepsFocus', 'noFollow'],
    },
    {
      state: 'read-only',
      layout: 'menubar',
      body: 'menubutton.view',
      expected: { views: ['menubar history.undo', 'closed grid'], edits: 0, next: null },
      faults: ['menuButtonKeepsFocus'],
    },
  ],
  menubarHover: [
    {
      // The mouse goes over another menu. The panel with the focus goes, and its keys work on.
      state: 'editable',
      layout: 'menubar',
      body: 'menuhover.keys',
      expected: {
        views: ['menubar menu-trigger', 'menubar history.undo', 'closed grid'],
        edits: 0,
        next: typedIn('A2'),
      },
      faults: ['noFollow'],
    },
    {
      state: 'read-only',
      layout: 'menubar',
      body: 'menuhover.view',
      expected: { views: ['menubar menu-trigger', 'closed grid'], edits: 0, next: null },
      faults: ['noFollow'],
    },
  ],
  button: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'button.stays',
      expected: { views: ['more grid', 'more grid'], active: [true, true], edits: 2 },
      faults: ['noPress', 'commandCloses'],
    },
    {
      state: 'editable',
      layout: 'bar',
      body: 'button.types',
      expected: { ...DONE, active: true },
      faults: ['noPress'],
    },
    {
      state: 'read-only',
      layout: 'panel',
      body: 'button.refused',
      expected: { ...REFUSED, at: 'more grid', active: false },
      faults: ['anyState'],
    },
    {
      state: 'read-only',
      layout: 'panel',
      body: 'button.zooms',
      expected: { at: 'more grid', zoomed: true, edits: 0 },
      faults: ['noPress', 'commandCloses'],
    },
  ],
  main: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'main.applies',
      expected: { ...DONE, value: YELLOW },
      faults: ['noPress', 'keepPanel'],
    },
    {
      state: 'editable',
      layout: 'bar',
      body: 'main.last',
      expected: { at: 'closed grid', values: [SWATCH, SWATCH], edits: 2, next: typedIn('A3') },
      faults: ['noPress', 'forgetColor'],
    },
    {
      state: 'read-only',
      layout: 'panel',
      body: 'main.refused',
      expected: { ...REFUSED, at: 'more grid', value: 'none' },
      faults: ['anyState'],
    },
  ],
  swatch: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'part.applies',
      arg: 'swatch',
      expected: { ...DONE, value: SWATCH },
      faults: ['noPress', 'keepPanel'],
    },
    {
      state: 'editable',
      layout: 'bar',
      body: 'swatch.font',
      expected: { ...DONE, value: SWATCH },
      faults: ['noPress'],
    },
    ...inView('swatch'),
  ],
  clear: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'clear.fill',
      expected: { ...DONE, values: [YELLOW, 'none'], edits: 2 },
      faults: ['noPress', 'keepPanel'],
    },
    ...inView('clear'),
  ],
  hex: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'part.applies',
      arg: 'hex',
      expected: { ...DONE, value: HEX },
      // The field held the focus, so the grid takes it back.
      faults: ['noPress', 'keepPanel', 'keepFocus'],
    },
    {
      state: 'editable',
      layout: 'panel',
      body: 'hex.unfinished',
      expected: { disabled: [true, false], view: 'more+colors hex', at: 'closed grid', value: HEX },
      faults: ['noPress', 'keepPanel', 'keepFocus'],
    },
    ...inView('hex'),
  ],
  list: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'part.applies',
      arg: 'list',
      expected: { ...DONE, value: DATE.value },
      faults: ['noPress', 'keepPanel'],
    },
    {
      // The choice commits the open cell edit first, and the keyboard goes back to the cell.
      state: 'editable',
      layout: 'panel',
      body: 'list.draft',
      expected: { ...DONE, content: DRAFT, value: DATE.value, edits: 2 },
      faults: ['noPress', 'keepPanel'],
    },
    {
      // An edit that does not commit keeps its text and the keyboard, and no format is set.
      state: 'editable',
      layout: 'panel',
      body: 'list.unreadable',
      expected: { at: 'closed editor', draft: UNREADABLE, value: NO_FORMAT, edits: 0 },
      faults: ['noPress', 'keepPanel'],
    },
    ...inView('list'),
  ],
  menu: [
    {
      state: 'editable',
      layout: 'bar',
      body: 'menu.clears',
      expected: { ...DONE, content: '', next: typedIn('A1') },
      faults: ['noPress'],
    },
    ...inView('menu'),
  ],
  more: [
    {
      // A mouse open closes the panel, because the focus does not go back to it.
      state: 'editable',
      layout: 'panel',
      body: 'more.mouse',
      expected: { ...DONE, views: ['more+list grid', 'dialog code'], edits: 0 },
      faults: ['noPress'],
    },
    {
      state: 'editable',
      layout: 'panel',
      body: 'more.keyboard',
      expected: {
        views: [
          'more+list option',
          'more+list number.custom',
          'more+dialog code',
          'more number.format',
        ],
        edits: 0,
      },
      faults: ['noPress', 'noOpener', 'noModal'],
    },
    {
      state: 'editable',
      layout: 'panel',
      body: 'more.unreadable',
      expected: { views: ['more+list editor', 'more editor'], draft: UNREADABLE, edits: 0 },
      faults: ['noPress'],
    },
    ...inView('more'),
  ],
  opener: [
    {
      state: 'editable',
      layout: 'dialogButton',
      body: 'opener.mouse',
      expected: { ...DONE, view: 'dialog code', starts: [true], edits: 0 },
      faults: ['noPress'],
    },
    {
      state: 'editable',
      layout: 'dialogButton',
      body: 'opener.keyboard',
      expected: { views: ['dialog code', 'closed number.custom'], starts: [true] },
      faults: ['noPress', 'noOpener'],
    },
    {
      state: 'read-only',
      layout: 'dialogButton',
      body: 'opener.refused',
      expected: { ...REFUSED, at: 'closed grid', starts: [] },
      faults: ['anyState'],
    },
  ],
  escape: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'escape.nested',
      expected: {
        views: ['more+list option', 'more number.format', 'closed more-button'],
        edits: 0,
      },
      faults: ['noEscape', 'bothClose'],
    },
    {
      // The Escape belongs to the open list. It does not cancel the cell edit under it.
      state: 'editable',
      layout: 'bar',
      body: 'escape.draft',
      expected: { views: ['list editor', 'closed editor'], draft: DRAFT },
      faults: ['noEscape', 'passOn'],
    },
    {
      state: 'editable',
      layout: 'panel',
      body: 'escape.dialog',
      expected: { views: ['more+dialog code', 'more number.format', 'closed more-button'] },
      faults: ['noModal', 'noEscape'],
    },
    {
      state: 'read-only',
      layout: 'panel',
      body: 'escape.view',
      expected: { views: ['more grid', 'closed grid'], cell: 'A3' },
      faults: ['noEscape'],
    },
  ],
  outside: [
    {
      state: 'editable',
      layout: 'panel',
      body: 'outside.grid',
      expected: { views: ['more+list grid', 'more+list grid', 'closed grid'] },
      faults: ['noOutside'],
    },
    {
      // A press on Cancel is in a dialog above the panel. A press on the grid is not.
      state: 'editable',
      layout: 'panel',
      body: 'outside.dialog',
      expected: { views: ['more+dialog code', 'more number.format', 'closed grid'] },
      faults: ['noModal', 'noOutside'],
    },
    {
      state: 'editable',
      layout: 'panel',
      body: 'outside.host-modal',
      expected: { views: ['more grid', 'closed grid'] },
      faults: ['anyModal', 'noOutside'],
    },
    {
      state: 'read-only',
      layout: 'panel',
      body: 'outside.view',
      expected: { views: ['more grid', 'more grid', 'closed grid'] },
      faults: ['noOutside'],
    },
  ],
  // The live listeners of a popup on the document: one for a press, one for a focus move, and two
  // for the keys (Escape, and the keys of a popup that a press opened).
  popup: [
    {
      state: 'active',
      layout: 'bar',
      body: 'popup.listens',
      expected: { live: { press: 1, focus: 1, key: 2 }, views: ['list grid', 'closed grid'] },
      faults: ['earlyStop'],
    },
    {
      // The close of the list inside the panel leaves the listeners of the panel.
      state: 'active',
      layout: 'panel',
      body: 'popup.nested',
      expected: { press: [1, 2, 1], views: ['more grid', 'more+list grid', 'more grid'] },
      faults: ['earlyStop', 'keepListeners'],
    },
    {
      state: 'disposed',
      layout: 'panel',
      body: 'popup.stops',
      expected: { live: { press: 0, focus: 0, key: 0 }, at: 'closed grid' },
      faults: ['keepListeners'],
    },
    {
      state: 'disposed',
      layout: 'panel',
      body: 'popup.unmounted',
      expected: { open: 2, live: { press: 0, focus: 0, key: 0 }, status: 'ready', cell: 'A3' },
      faults: ['keepListeners'],
    },
  ],
  // The live listeners of an open menu of the menu bar on the document, the same four as a popup.
  menubar: [
    {
      // The keyboard is in the open menu. A press on Bold closes it and runs, and the next key
      // edits the active cell.
      state: 'active',
      layout: 'menubar',
      body: 'menubar.press',
      expected: {
        live: { press: 1, focus: 1, key: 2 },
        views: ['menubar history.undo', 'closed grid'],
        active: true,
        edits: 1,
        next: typedIn('A2'),
      },
      faults: ['earlyStop', 'menuKeepsFocus', 'noOutside'],
    },
    {
      // Right arrow goes to the next menu: one cleanup, and one set of listeners again.
      state: 'active',
      layout: 'menubar',
      body: 'menubar.next',
      expected: {
        live: [
          { press: 1, focus: 1, key: 2 },
          { press: 1, focus: 1, key: 2 },
        ],
        views: ['menubar history.undo', 'menubar view.zoomIn'],
      },
      faults: ['earlyStop', 'keepListeners', 'keepLast'],
    },
    {
      // The close leaves no listener. A press on Bold then takes the focus from the menu button.
      state: 'disposed',
      layout: 'menubar',
      body: 'menubar.stops',
      expected: {
        live: { press: 0, focus: 0, key: 0 },
        views: ['closed grid', 'closed menu-trigger', 'closed grid'],
        edits: 2,
      },
      faults: ['keepListeners', 'keepLast', 'barKeepsFocus'],
    },
    {
      // With the menu closed, Escape belongs to the cell edit of the next key.
      state: 'disposed',
      layout: 'menubar',
      body: 'menubar.escape',
      expected: { next: typedIn('A2'), at: 'closed grid', draft: null, edits: 1 },
      faults: ['keepListeners', 'menuKeepsFocus'],
    },
    {
      state: 'disposed',
      layout: 'menubar',
      body: 'menubar.unmounted',
      expected: {
        open: { press: 1, focus: 1, key: 2 },
        live: { press: 0, focus: 0, key: 0 },
        status: 'ready',
        next: typedIn('A3'),
      },
      faults: ['earlyStop', 'keepListeners', 'keepLast'],
    },
  ],
  frame: [
    {
      state: 'active',
      layout: 'dialogButton',
      body: 'frame.holds',
      expected: { views: ['dialog code', 'dialog code'], open: [true, true], problem: true },
      faults: ['frameEarly'],
    },
    {
      // One close moves the focus once, to the control that opened the dialog.
      state: 'disposed',
      layout: 'dialogButton',
      body: 'frame.cancel',
      expected: { at: 'closed number.custom', open: false, moves: ['number.custom'], edits: 0 },
      faults: ['noRestore', 'noOpener'],
    },
    {
      state: 'disposed',
      layout: 'panel',
      body: 'frame.apply',
      expected: { ...DONE, view: 'more+dialog code', value: CODE },
      faults: ['noRestore', 'dialogKeepsPanel'],
    },
  ],
  current: [
    {
      // The dialog closes when its slot is disabled under it.
      state: 'active',
      layout: 'dialogButton',
      body: 'current.view',
      expected: { views: ['dialog code', 'closed grid'], answers: [true, false], edits: 0 },
      faults: ['anyStart', 'modeKept'],
    },
    {
      state: 'inactive',
      layout: 'dialogButton',
      body: 'current.closed',
      expected: { reads: 0, at: 'closed grid' },
      faults: ['keepOpen'],
    },
  ],
  apply: [
    {
      // The last Apply comes in the same turn as view mode, while the dialog still shows.
      state: 'active',
      layout: 'dialogButton',
      body: 'apply.steps',
      expected: { steps: ['unchanged', 'problem', 'closed'], at: 'closed grid', edits: 0 },
      faults: ['anyStart', 'modeKept'],
    },
    {
      state: 'inactive',
      layout: 'dialogButton',
      body: 'apply.closed',
      expected: { steps: [], at: 'closed grid' },
      faults: ['keepOpen'],
    },
  ],
  start: [
    {
      // One start holds. In the turn that brings view mode, a second press opens nothing: one
      // adapter reads the new state before it asks for a start, and the other one asks.
      state: 'active',
      layout: 'dialogButton',
      body: 'start.late',
      expected: { held: 1, views: ['dialog code', 'closed grid'] },
      faults: ['noStart', 'modeKept'],
    },
    {
      state: 'inactive',
      layout: 'dialogButton',
      body: 'start.closed',
      expected: { starts: [], at: 'closed grid' },
      faults: ['keepOpen'],
    },
  ],
};

/** `value` with its keys in order: the digest of an outcome reads them in the order they stand. */
export function ordered(value: unknown): unknown {
  if (typeof value !== 'object' || value === null || Array.isArray(value)) return value;
  const entries = Object.entries(value).sort(([a], [b]) => (a < b ? -1 : 1));
  return Object.fromEntries(entries.map(([key, inner]) => [key, ordered(inner)]));
}

const idOf = (runtime: string, subject: string, state: SubjectState, body: string) =>
  `toolbar-focus.${runtime}.${subject}.${state}.${body.split('.')[1]}`;

/** The checks of one adapter host. */
export const hostChecks = (host: Host): FocusCheck[] =>
  Object.entries(CHECKS).flatMap(([subject, rows]) =>
    rows.map((r) => ({
      ...r,
      expected: ordered(r.expected),
      check: idOf(host, subject, r.state, r.body),
      runtime: host,
      subject,
    }))
  );

/**
 * The faults of the checks of `setEditText`:
 * - `forgetsField`: the field that typed the text is not kept.
 * - `keepsAnyField`: the focused control is kept, with another text in it too.
 * - `keepsRefused`: the field of a refused text is kept.
 * - `gridSilent`: the grid does not hear that it took the keyboard, so the field stays kept.
 */
export type TextFault = 'forgetsField' | 'keepsAnyField' | 'keepsRefused' | 'gridSilent';

/**
 * The faults of the core checks. `deaf`: the document hears no press or focus move. `bubble`: the
 * listener waits for the event to come up. `keepListener`: a stop removes nothing. `plainReturn`:
 * the chrome gives the keyboard to the field of the edit as any focus move.
 */
export type CoreFault = 'deaf' | 'bubble' | 'keepListener' | 'plainReturn' | TextFault;

type CoreRow = Omit<SubmenuCheck<CoreFault>, 'check' | 'runtime' | 'subject'>;

/** The checks of the listener of `listenForOutsidePress`. `closes` counts its closes. */
const LISTENER: readonly CoreRow[] = [
  {
    // A press inside, a press outside, and a press on a surface that stops its events.
    state: 'active',
    body: 'closes',
    expected: { closes: [0, 1, 2], live: 1 },
    faults: ['deaf', 'bubble'],
  },
  {
    // A press in a dialog of the editor, in the dialog that holds the popup, and in a host's own.
    state: 'active',
    body: 'dialogs',
    expected: { closes: [0, 1, 2], live: 1 },
    faults: ['deaf'],
  },
  {
    // A press in another document, and then one in the document of the popup.
    state: 'inactive',
    body: 'elsewhere',
    expected: { closes: [0, 1] },
    faults: ['deaf'],
  },
  {
    state: 'reopened',
    body: 'again',
    expected: { closes: [1, 2], live: [1, 0, 1] },
    faults: ['deaf', 'keepListener'],
  },
  {
    state: 'disposed',
    body: 'stopped',
    expected: { closes: [1, 1], live: [1, 0] },
    faults: ['deaf', 'keepListener'],
  },
];

/** The checks of the listener of `listenForPopupFocusLeave`, as the ones of a press. */
const FOCUS_LEAVE: readonly CoreRow[] = [
  {
    // To an item, to the grid, to a field, and to a field in a box that stops its events.
    state: 'active',
    body: 'leave.moves',
    expected: { closes: [0, 0, 1, 2], live: 1 },
    faults: ['deaf', 'bubble'],
  },
  {
    // The chrome gives the keyboard back to the field of the open edit, and the popup stays. The
    // user then goes to another field and to the field of the edit.
    state: 'active',
    body: 'leave.returns',
    expected: { closes: [0, 1, 2], returned: true },
    faults: ['deaf', 'plainReturn'],
  },
  {
    // Into a dialog of the editor, the dialog that holds the popup, and a host's own.
    state: 'active',
    body: 'leave.dialogs',
    expected: { closes: [0, 1, 2], live: 1 },
    faults: ['deaf'],
  },
  {
    // A focus move in another document, and then one in the document of the popup.
    state: 'inactive',
    body: 'leave.elsewhere',
    expected: { closes: [0, 1] },
    faults: ['deaf'],
  },
  {
    state: 'reopened',
    body: 'leave.again',
    expected: { closes: [1, 2], live: [1, 0, 1] },
    faults: ['deaf', 'keepListener'],
  },
  {
    state: 'disposed',
    body: 'leave.stopped',
    expected: { closes: [1, 1], live: [1, 0] },
    faults: ['deaf', 'keepListener'],
  },
];

/**
 * The checks of `setEditText`: a text sets the open cell edit, a press on the toolbar closes a menu
 * that holds the focus, and the next key edits the text of the edit. `at` is the field that has the
 * keyboard then: `field`, the field of the host that typed, `cell`, the cell editor, or `other`.
 */
const EDIT_TEXT: readonly CoreRow[] = [
  {
    // The field types a formula. The caret of the user is after its first number.
    state: 'editable',
    body: 'text.formula',
    expected: {
      set: ['ok', 'ok'],
      closes: 1,
      at: 'field',
      text: '=17+2',
      stored: { A2: '=17+2' },
    },
    faults: ['forgetsField'],
  },
  {
    // Code sets a payment while the user is in a note of the host. The note takes no key.
    state: 'editable',
    body: 'text.payment',
    expected: {
      set: ['ok'],
      closes: 1,
      at: 'cell',
      text: '125',
      other: 'note',
      stored: { A2: '125' },
    },
    faults: ['keepsAnyField'],
  },
  {
    // The field types A2, and the user goes on in the grid with A3.
    state: 'editable',
    body: 'text.later',
    expected: {
      set: ['ok'],
      closes: 1,
      at: 'cell',
      text: '85',
      field: '12',
      stored: { A2: '12', A3: '85' },
    },
    faults: ['gridSilent'],
  },
  {
    // With no workbook, the field types nothing. Then code sets a payment in a new workbook.
    state: 'editable',
    body: 'text.refused',
    expected: {
      set: ['not-editable', 'ok'],
      closes: 1,
      at: 'cell',
      text: '125',
      field: '12',
      stored: { A2: '125' },
    },
    faults: ['keepsRefused'],
  },
];

const coreCheck =
  (subject: string) =>
  (r: CoreRow): SubmenuCheck<CoreFault> => ({
    ...r,
    expected: ordered(r.expected),
    check: idOf('core', subject, r.state, r.body),
    runtime: 'core',
    subject,
  });

export const coreChecks = (): SubmenuCheck<CoreFault>[] => [
  ...LISTENER.map((r) => ({
    ...r,
    check: `toolbar-focus.core.listener.${r.state}.${r.body}`,
    runtime: 'core' as const,
    subject: 'listener',
  })),
  ...FOCUS_LEAVE.map(coreCheck('focusLeave')),
  ...EDIT_TEXT.map(coreCheck('editText')),
];

/** Every check, for the tests. */
export const allChecks = (): SubmenuCheck<string>[] => [
  ...coreChecks(),
  ...HOSTS.flatMap(hostChecks),
];
