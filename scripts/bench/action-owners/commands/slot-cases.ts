// The slot route cases: the other slots of the menu bar, the grid context menu and a toolbar
// that the command boundary changed (`packages/core/src/editor/menu-commands.ts`,
// `command-boundary.ts`). Each press is one editor command: the root hears one change, and the
// workbook gets at most one revision. Each slot has a case in edit mode and in view mode. View
// mode leaves Open, Select all and the zoom enabled, and disables the slots that write the
// workbook (`menuSlotState`). A control presses a slot in a state that disables it.
//
// A toolbar has no Open: Open needs the menu bar's `onOpen` (`XlsxEditorToolbar`), so the
// toolbar row is disabled in both modes.

import type { RouteCase, RouteStep } from './route-cases.ts';
import type { Observation } from './evidence.ts';
import type { RouteChrome, RouteSlot } from './page/routes-probe.ts';
import type { SubjectKey } from './subjects.ts';

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const RESET: RouteStep = { k: 'reset' };
const editor = (op: Extract<RouteStep, { k: 'editor' }>['op'], as?: string): RouteStep => ({
  k: 'editor',
  op,
  ...(as ? { as } : {}),
});

/** One case of a slot, before the route and the adapter fill it in. */
interface SlotCase {
  readonly name: string;
  readonly state: 'editable' | 'read-only';
  readonly role: 'positive' | 'control';
  readonly expected: string;
  readonly mode?: 'edit' | 'view';
  readonly book?: 'first' | 'pair';
  /** The steps before the `reset` step. */
  readonly setup?: readonly RouteStep[];
  readonly pick?: 'second' | 'broken';
  readonly want: Observation;
}

/** The whole sheet, as a selection reference. */
const ALL = 'A1:XFD1048576';

/** The cases of each slot, the same in each route that has the slot. */
const CASES: Readonly<Partial<Record<RouteSlot, readonly SlotCase[]>>> = {
  'edit.selectAll': [
    {
      name: 'selects',
      state: 'editable',
      role: 'positive',
      expected: 'selected-all',
      want: { selectionRef: ALL, changes: 1, edits: 0 },
    },
    {
      name: 'view-selects',
      state: 'read-only',
      role: 'positive',
      expected: 'selected-all',
      mode: 'view',
      want: { selectionRef: ALL, edits: 0 },
    },
  ],
  'file.open': [
    {
      name: 'opens-picked',
      state: 'editable',
      role: 'positive',
      expected: 'opened-picked',
      want: { pressed: 'chooser', content: '5', refusal: null },
    },
    {
      name: 'view-opens-picked',
      state: 'read-only',
      role: 'positive',
      expected: 'opened-picked',
      mode: 'view',
      want: { pressed: 'chooser', content: '5', refusal: null },
    },
    {
      name: 'broken-keeps',
      state: 'editable',
      role: 'control',
      expected: 'refused-open-failed',
      pick: 'broken',
      want: { pressed: 'chooser', content: '1', refusal: 'open-failed' },
    },
  ],
  'merge.merge': mergeCases('merged'),
  'merge.mergeCenter': mergeCases('merged'),
  'merge.unmerge': [
    {
      name: 'unmerges',
      state: 'editable',
      role: 'positive',
      expected: 'unmerged',
      book: 'pair',
      setup: [editor('range'), editor('merge', 'merged')],
      want: { merged: 'true', edits: 1, changes: 1, refusal: null },
    },
    {
      name: 'view-disabled',
      state: 'read-only',
      role: 'positive',
      expected: 'disabled',
      book: 'pair',
      setup: [editor('range'), editor('merge', 'merged'), editor('view', 'viewed')],
      want: { merged: 'true', viewed: 'true', edits: 0 },
    },
    {
      name: 'none-disabled',
      state: 'editable',
      role: 'control',
      expected: 'disabled',
      book: 'pair',
      setup: [editor('range')],
      want: { edits: 0, changes: 0 },
    },
  ],
  'sheet.add': [
    {
      name: 'adds',
      state: 'editable',
      role: 'positive',
      expected: 'sheet-added',
      want: { sheets: 2, edits: 1, changes: 1 },
    },
    {
      name: 'view-disabled',
      state: 'read-only',
      role: 'positive',
      expected: 'disabled',
      mode: 'view',
      want: { sheets: 1, edits: 0, changes: 0 },
    },
  ],
  'view.headings': [
    {
      // The generated workbook hides the headings (`showRowColHeaders`): the press shows them.
      name: 'shows',
      state: 'editable',
      role: 'positive',
      expected: 'headings-shown',
      want: { headings: true, edits: 1, changes: 1 },
    },
    {
      name: 'view-disabled',
      state: 'read-only',
      role: 'positive',
      expected: 'disabled',
      mode: 'view',
      want: { headings: false, edits: 0, changes: 0 },
    },
  ],
  'view.zoomIn': zoomCases('zoomMax', 1.1, 4),
  'view.zoomOut': zoomCases('zoomMin', 0.9, 0.1),
  'view.zoomReset': [
    {
      name: 'resets',
      state: 'editable',
      role: 'positive',
      expected: 'zoom-reset',
      setup: [editor('zoom')],
      want: { zoom: 1, changes: 1, edits: 0 },
    },
    {
      name: 'view-resets',
      state: 'read-only',
      role: 'positive',
      expected: 'zoom-reset',
      mode: 'view',
      setup: [editor('zoom')],
      want: { zoom: 1, edits: 0 },
    },
    {
      name: 'actual-disabled',
      state: 'editable',
      role: 'control',
      expected: 'disabled',
      want: { zoom: 1, changes: 0 },
    },
  ],
};

/** Merge and Merge and center: A1:B1 of `pair` holds one value; `first` has one in B1 too. */
function mergeCases(expected: string): readonly SlotCase[] {
  return [
    {
      name: 'merges',
      state: 'editable',
      role: 'positive',
      expected,
      book: 'pair',
      setup: [editor('range', 'range')],
      want: { range: 'true', selectionRef: 'A1:B1', edits: 1, changes: 1, refusal: null },
    },
    {
      name: 'view-disabled',
      state: 'read-only',
      role: 'positive',
      expected: 'disabled',
      mode: 'view',
      book: 'pair',
      setup: [editor('range', 'range')],
      want: { range: 'true', edits: 0, changes: 0 },
    },
    {
      // A merge keeps only the top-left value: the menus never drop the value in B1.
      name: 'drops-values-disabled',
      state: 'editable',
      role: 'control',
      expected: 'disabled',
      setup: [editor('range', 'range')],
      want: { range: 'true', edits: 0, changes: 0, content: '1' },
    },
  ];
}

/**
 * Zoom in or out from 100%: one step to `next` in each mode, and no step at the limit
 * (`MAX_ZOOM` 4, `MIN_ZOOM` 0.1).
 */
function zoomCases(limit: 'zoomMax' | 'zoomMin', next: number, atLimit: number): SlotCase[] {
  return [
    {
      name: 'steps',
      state: 'editable',
      role: 'positive',
      expected: 'zoom-stepped',
      want: { zoom: next, changes: 1, edits: 0 },
    },
    {
      name: 'view-steps',
      state: 'read-only',
      role: 'positive',
      expected: 'zoom-stepped',
      mode: 'view',
      want: { zoom: next, edits: 0 },
    },
    {
      name: 'limit-disabled',
      state: 'editable',
      role: 'control',
      expected: 'disabled',
      setup: [editor(limit)],
      want: { zoom: atLimit, changes: 0 },
    },
  ];
}

/** The routes of each slot, with the subject of each route. */
const ROUTES: Readonly<Partial<Record<RouteSlot, Partial<Record<RouteChrome, SubjectKey>>>>> = {
  'edit.selectAll': { menubar: 'selectAllMenubar', toolbar: 'selectAllToolbar' },
  'file.open': { menubar: 'openMenubar', toolbar: 'openToolbar' },
  'merge.merge': { menubar: 'mergeMenubar', context: 'mergeContext', toolbar: 'mergeToolbar' },
  'merge.mergeCenter': { menubar: 'mergeCenterMenubar', toolbar: 'mergeCenterToolbar' },
  'merge.unmerge': {
    menubar: 'unmergeMenubar',
    context: 'unmergeContext',
    toolbar: 'unmergeToolbar',
  },
  'sheet.add': { menubar: 'sheetAddMenubar', toolbar: 'sheetAddToolbar' },
  'view.headings': { menubar: 'headingsMenubar', toolbar: 'headingsToolbar' },
  'view.zoomIn': { menubar: 'zoomInMenubar', toolbar: 'zoomInToolbar' },
  'view.zoomOut': { menubar: 'zoomOutMenubar', toolbar: 'zoomOutToolbar' },
  'view.zoomReset': { menubar: 'zoomResetMenubar', toolbar: 'zoomResetToolbar' },
};

/** The toolbar Open row: disabled in both modes, with no file chooser. */
const TOOLBAR_OPEN: readonly SlotCase[] = [
  {
    name: 'disabled',
    state: 'editable',
    role: 'positive',
    expected: 'disabled',
    want: { pressed: 'no-chooser', content: '1', changes: 0 },
  },
  {
    name: 'view-disabled',
    state: 'read-only',
    role: 'positive',
    expected: 'disabled',
    mode: 'view',
    want: { pressed: 'no-chooser', content: '1', changes: 0 },
  },
];

/** The slot ID in a check ID, which has no capitals: `edit.selectAll` gives `edit.select-all`. */
const slugOf = (slot: RouteSlot): string => slot.replace(/[A-Z]/g, (c) => `-${c.toLowerCase()}`);

function caseOf(chrome: RouteChrome, slot: RouteSlot, subject: SubjectKey, c: SlotCase) {
  const press: RouteStep = {
    k: 'click',
    target: chrome,
    slot,
    as: 'pressed',
    ...(c.pick ? { pick: c.pick } : {}),
  };
  return {
    mode: c.mode ?? 'edit',
    chrome,
    ...(c.book ? { book: c.book } : {}),
    subjects: { react: subject, vue: subject },
    name: `${slugOf(slot)}.${chrome}.${c.name}`,
    state: c.state,
    role: c.role,
    expected: c.expected,
    steps: [FOCUS_GRID, ...(c.setup ?? []), RESET, press],
    want: c.want,
  } satisfies RouteCase;
}

export const SLOT_CASES: readonly RouteCase[] = Object.entries(ROUTES).flatMap(([slot, routes]) =>
  Object.entries(routes).flatMap(([chrome, subject]) => {
    const cases =
      slot === 'file.open' && chrome === 'toolbar' ? TOOLBAR_OPEN : CASES[slot as RouteSlot]!;
    return cases.map((c) => caseOf(chrome as RouteChrome, slot as RouteSlot, subject, c));
  })
);
