// The cell editor cases: the composition of an input method in the open cell editor, and the
// close of the cell editor, in a real mounted adapter. The delayed command stamp changed both
// sites (`packages/core/src/editor/cell-editor.ts`): each composition event and each close
// counts as a change of the edit. The browser fires the composition events itself
// (`browser-checks.ts`, `compose`).
//
// In view mode no cell editor opens, so a composition makes no edit. A closed editor is hidden.
// After the root unmounts, the editor is destroyed, and a cancel of its edit does nothing.

import type { RouteCase, RouteStep } from './route-cases.ts';
import type { SubjectKey } from './subjects.ts';

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const RESET: RouteStep = { k: 'reset' };
const TYPE_X: RouteStep = { k: 'press', key: 'x' };
const START: RouteStep = { k: 'compose', op: 'start', text: 'あ' };
const COMMIT: RouteStep = { k: 'compose', op: 'commit', text: 'あ' };
const COMPOSING: RouteStep = { k: 'composing', as: 'during' };

const base = (subject: SubjectKey) => ({ subjects: { react: subject, vue: subject } }) as const;

export const CELL_EDITOR_CASES: readonly RouteCase[] = [
  {
    ...base('compositionStart'),
    mode: 'edit',
    name: 'cell-editor.composition-start',
    state: 'editable',
    role: 'positive',
    expected: 'composing-shown',
    steps: [FOCUS_GRID, TYPE_X, RESET, START, COMPOSING],
    want: { focused: 'true', during: 'true', editing: true, edits: 0 },
  },
  {
    ...base('compositionStart'),
    mode: 'view',
    name: 'cell-editor.composition-start-view',
    state: 'read-only',
    role: 'positive',
    expected: 'no-edit',
    steps: [FOCUS_GRID, RESET, START, COMPOSING],
    want: { during: 'false', editing: false, edits: 0, editorShown: false },
  },
  {
    ...base('compositionEnd'),
    mode: 'edit',
    name: 'cell-editor.composition-end',
    state: 'editable',
    role: 'positive',
    expected: 'composed',
    steps: [FOCUS_GRID, TYPE_X, RESET, START, COMMIT, COMPOSING],
    want: { during: 'false', editing: true, editText: 'xあ', edits: 0 },
  },
  {
    ...base('compositionEnd'),
    mode: 'view',
    name: 'cell-editor.composition-end-view',
    state: 'read-only',
    role: 'positive',
    expected: 'no-edit',
    steps: [FOCUS_GRID, RESET, START, COMMIT, COMPOSING],
    want: { during: 'false', editing: false, edits: 0, editorShown: false },
  },
  {
    ...base('cellEditorClose'),
    mode: 'edit',
    name: 'cell-editor.close-commits',
    state: 'active',
    role: 'positive',
    expected: 'closed-committed',
    // Enter commits the edit: one command, one change, and the editor closes and hides.
    steps: [FOCUS_GRID, TYPE_X, RESET, { k: 'press', key: 'Enter' }],
    want: { editing: false, editorShown: false, edits: 1, changes: 1 },
  },
  {
    ...base('cellEditorClose'),
    mode: 'edit',
    name: 'cell-editor.close-after-unmount',
    state: 'disposed',
    role: 'positive',
    expected: 'disposed-silent',
    steps: [FOCUS_GRID, TYPE_X, { k: 'unmount' }, { k: 'editor', op: 'cancel', as: 'cancelled' }],
    want: { cancelled: 'done', cellEditors: 0 },
  },
];
