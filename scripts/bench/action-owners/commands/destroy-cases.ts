// The destroy cases: the destroy of the editor in a real mounted adapter root (`Editor.destroy`,
// `packages/core/src/editor/xlsx-editor.ts`). The core case of the instance's `destroy` is in
// `core-cases.ts` (`DESTROY_CASES`).
//
// The page hears the editor as a host that saves on each edit does (`listen`,
// `page/routes-probe.ts`): for each `change` with no `source`, it saves. A destroy commits the open
// edit, and the listeners hear its change while the workbook is still open, so the save holds the
// edit: the read opens the saved bytes and finds the typed text in A1. While an input method
// composes, the edit is dropped, and the listeners hear `edit-dropped`. Then the snapshot is the
// empty one: no sheet, no active cell, no selection, no edit, no refusal, and no cell editor in
// the page. The destroy comes from the host directly (`active`), or from the unmount of the root,
// which detaches the surface first (`disposed`). After it, a load opens nothing.
//
// Each `want` was written from the documented contract of `destroy` (`editor-instance.ts`), not
// from a run.

import type { RouteCase, RouteStep } from './route-cases.ts';

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const TYPE_7: RouteStep = { k: 'press', key: '7' };
const LISTEN: RouteStep = { k: 'listen' };
const RESET: RouteStep = { k: 'reset' };
const DESTROY: RouteStep = { k: 'destroy', as: 'destroyed' };
const RELOAD: RouteStep = { k: 'reload', as: 'reloaded' };

/** The snapshot of a destroyed editor, and its page: nothing of the workbook stays. */
const CLEAN = {
  status: 'empty',
  sheets: 0,
  active: null,
  selectionRef: null,
  editing: false,
  editText: null,
  refusal: null,
  cellEditors: 0,
} as const;

/** The edit `7` in A1 was heard once, on the open workbook, and the save holds it. */
const SAVED_EDIT = {
  heard: 1,
  heardStatus: 'ready',
  heardContent: '7',
  closes: 0,
  rejected: null,
  savedContent: '7',
} as const;

const base = { subjects: { react: 'editorDestroy', vue: 'editorDestroy' } } as const;

export const DESTROY_CASES: readonly RouteCase[] = [
  {
    ...base,
    mode: 'edit',
    name: 'destroy.direct-saves-last-edit',
    state: 'active',
    role: 'positive',
    expected: 'edit-saved-then-empty',
    // One notice of the commit: the root hears one change too.
    steps: [FOCUS_GRID, TYPE_7, LISTEN, RESET, DESTROY],
    want: { focused: 'true', destroyed: 'empty', changes: 1, ...SAVED_EDIT, ...CLEAN },
  },
  {
    ...base,
    mode: 'edit',
    name: 'destroy.direct-drops-composing',
    state: 'active',
    role: 'positive',
    expected: 'edit-dropped-then-empty',
    // The host's formula bar gives the edit its text as a composition (`barCompose`).
    steps: [
      FOCUS_GRID,
      TYPE_7,
      { k: 'editor', op: 'barCompose', as: 'composed' },
      LISTEN,
      RESET,
      DESTROY,
    ],
    want: {
      composed: 'true',
      destroyed: 'empty',
      changes: 1,
      heard: 0,
      closes: 0,
      rejected: 'edit-dropped',
      savedContent: null,
      ...CLEAN,
    },
  },
  {
    ...base,
    mode: 'edit',
    name: 'destroy.direct-no-edit-silent',
    state: 'active',
    role: 'control',
    expected: 'silent-then-empty',
    // No open edit: the destroy tells no one, and nothing is saved.
    steps: [FOCUS_GRID, LISTEN, RESET, DESTROY],
    want: {
      destroyed: 'empty',
      changes: 0,
      heard: 0,
      closes: 0,
      rejected: null,
      savedContent: null,
      ...CLEAN,
    },
  },
  {
    ...base,
    mode: 'edit',
    name: 'destroy.unmount-saves-last-edit',
    state: 'disposed',
    role: 'positive',
    expected: 'edit-saved-then-empty',
    // The unmount destroys the editor; a later load of the same bytes opens nothing.
    steps: [FOCUS_GRID, TYPE_7, LISTEN, RESET, { k: 'unmount', as: 'unmounted' }, RELOAD],
    want: { unmounted: '1', reloaded: 'empty', editors: 1, ...SAVED_EDIT, ...CLEAN },
  },
  {
    ...base,
    mode: 'edit',
    name: 'destroy.load-after-destroy-opens-nothing',
    state: 'disposed',
    role: 'control',
    expected: 'refused-after-destroy',
    // After the destroy, a load answers with the empty snapshot, and a selection is refused.
    steps: [FOCUS_GRID, LISTEN, RESET, DESTROY, RELOAD, { k: 'editor', op: 'home', as: 'home' }],
    want: {
      destroyed: 'empty',
      reloaded: 'empty',
      home: 'false',
      changes: 0,
      heard: 0,
      savedContent: null,
      ...CLEAN,
    },
  },
];
