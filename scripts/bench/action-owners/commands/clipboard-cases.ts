// The clipboard route cases: Edit > Cut, Copy and Paste in the menu bar, in the grid context
// menu, and in toolbar slots, each pressed in a real mounted adapter. The read of the clipboard
// waits in the page (`page/routes-probe.ts`) until a `clip` step settles it, so a case can
// change the editor between the press of Paste and the paste.
//
// The contract (`packages/core/src/editor/delayed-command.ts`, `menu-commands.ts`): the paste
// lands only on the workbook and sheet of the press, at its revision and mode (also a change of
// mode and back counts), with the selection and cell edit of the press when the read ends (a
// selection that moved away and back is the same selection), as one editor command. Otherwise
// nothing changes and the refusal is `stale-revision`. A copy or a cut after the press is such
// a change, also a copy and Escape together: the paste never takes cells that were copied after
// its press. Nor does it take a cut whose write still runs or failed, so a refused cut moves
// nothing. A refused read shows `clipboard-read`. A workbook that another open replaced gets no
// edit and no refusal. Where the grid takes no copy event, Copy and Cut write the text with the
// clipboard of the page: a refused write shows `clipboard-write` and ends the copy or cut; a
// write that fails later shows it only at the revision and cell edit of its command. In view
// mode, Paste and Cut are disabled, and Copy still copies.
//
// Each route has the same cases. `edits` counts the workbook revisions after the `reset` step,
// `changes` the root's change callbacks, and `written` the text of the command's last write of
// the page clipboard (`writeClipboard`).

import type { RouteCase, RouteStep } from './route-cases.ts';
import { CLIP_TEXT, type RouteChrome } from './page/routes-probe.ts';
import type { SubjectKey } from './subjects.ts';

type RouteSubjects = Readonly<Record<'copy' | 'cut' | 'paste', SubjectKey>>;

const ROUTES: readonly { readonly chrome: RouteChrome; readonly subjects: RouteSubjects }[] = [
  {
    chrome: 'menubar',
    subjects: { paste: 'pasteMenubar', copy: 'copyMenubar', cut: 'cutMenubar' },
  },
  {
    chrome: 'context',
    subjects: { paste: 'pasteContext', copy: 'copyContext', cut: 'cutContext' },
  },
  {
    chrome: 'toolbar',
    subjects: { paste: 'pasteToolbar', copy: 'copyToolbar', cut: 'cutToolbar' },
  },
];

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const RESET: RouteStep = { k: 'reset' };
const RESOLVE: RouteStep = { k: 'clip', op: 'resolve', as: 'settled' };
const REJECT: RouteStep = { k: 'clip', op: 'reject', as: 'settled' };
const resolveWith = (text: string): RouteStep => ({
  k: 'clip',
  op: 'resolve',
  text,
  as: 'settled',
});

function pasteCases(chrome: RouteChrome, subject: SubjectKey): RouteCase[] {
  const base = {
    mode: 'edit',
    chrome,
    subjects: { react: subject, vue: subject },
  } as const;
  const press: RouteStep = { k: 'click', target: chrome };
  const keepsFocus: RouteCase = {
    ...base,
    name: `paste.${chrome}.keeps-focus`,
    state: 'editable',
    role: 'positive',
    expected: 'pasted-keeps-focus',
    // The keyboard moves out of the editor while the read waits: the text lands in the edit of
    // the press, and the end of the paste does not take the keyboard back.
    steps: [
      FOCUS_GRID,
      { k: 'press', key: 'x' },
      RESET,
      press,
      { k: 'outside', as: 'outside' },
      RESOLVE,
    ],
    want: {
      outside: 'true',
      settled: '1',
      editing: true,
      editText: `x${CLIP_TEXT}`,
      focusOutside: true,
      refusal: null,
    },
  };
  const staleDraft: RouteCase = {
    ...base,
    name: `paste.${chrome}.stale-draft`,
    state: 'editable',
    role: 'control',
    expected: 'refused-stale-revision',
    // The open cell edit changes while the read waits: the text would land in another draft.
    steps: [FOCUS_GRID, { k: 'press', key: 'x' }, RESET, press, { k: 'press', key: 'y' }, RESOLVE],
    want: {
      settled: '1',
      clipReads: 1,
      edits: 0,
      editing: true,
      editText: 'xy',
      refusal: 'stale-revision',
    },
  };
  // The formula bar of the host gives the open edit its own text while the read waits. With no
  // composition the edit does not change, and the paste lands. A composition in the bar is a
  // change of the edit also when the text stays the same (`CellEditor.setText`), as a
  // composition in the cell editor is: the paste is refused.
  const bar = (op: 'barSame' | 'barCompose' | 'barEnd', as: string): RouteStep => ({
    k: 'editor',
    op,
    as,
  });
  const barSame: RouteCase = {
    ...base,
    name: `paste.${chrome}.bar-same-text`,
    state: 'editable',
    role: 'positive',
    expected: 'pasted-once',
    steps: [FOCUS_GRID, { k: 'press', key: 'x' }, RESET, press, bar('barSame', 'same'), RESOLVE],
    want: { same: 'true', settled: '1', editing: true, editText: `x${CLIP_TEXT}`, refusal: null },
  };
  const barComposition: RouteCase = {
    ...base,
    name: `paste.${chrome}.stale-bar-composition`,
    state: 'editable',
    role: 'control',
    expected: 'refused-stale-revision',
    steps: [
      FOCUS_GRID,
      { k: 'press', key: 'x' },
      RESET,
      press,
      bar('barCompose', 'started'),
      bar('barEnd', 'ended'),
      RESOLVE,
    ],
    want: {
      started: 'true',
      ended: 'true',
      settled: '1',
      clipReads: 1,
      edits: 0,
      editing: true,
      editText: 'x',
      refusal: 'stale-revision',
    },
  };
  return [
    {
      ...base,
      name: `paste.${chrome}.lands`,
      state: 'editable',
      role: 'positive',
      expected: 'pasted-once',
      steps: [FOCUS_GRID, RESET, press, RESOLVE],
      want: {
        focused: 'true',
        settled: '1',
        clipReads: 1,
        edits: 1,
        changes: 1,
        content: CLIP_TEXT,
        active: 'A1',
        refusal: null,
      },
    },
    {
      ...base,
      name: `paste.${chrome}.stale-selection`,
      state: 'editable',
      role: 'control',
      expected: 'refused-stale-revision',
      // The selection moves while the read waits: the paste would land on another cell.
      steps: [FOCUS_GRID, RESET, press, { k: 'editor', op: 'select' }, RESOLVE],
      want: {
        settled: '1',
        clipReads: 1,
        edits: 0,
        content: '2',
        active: 'B1',
        refusal: 'stale-revision',
      },
    },
    {
      ...base,
      name: `paste.${chrome}.replaced-workbook`,
      state: 'editable',
      role: 'control',
      expected: 'dropped-silently',
      // Another open replaced the workbook while the read waited: no edit and no refusal.
      steps: [FOCUS_GRID, RESET, press, { k: 'reload', as: 'reloaded' }, RESOLVE],
      want: {
        reloaded: 'ready',
        settled: '1',
        clipReads: 1,
        edits: 0,
        content: '1',
        active: 'A1',
        refusal: null,
      },
    },
    {
      ...base,
      name: `paste.${chrome}.read-refused`,
      state: 'editable',
      role: 'control',
      expected: 'refused-clipboard-read',
      steps: [FOCUS_GRID, RESET, press, REJECT],
      want: {
        settled: '1',
        clipReads: 1,
        edits: 0,
        content: '1',
        active: 'A1',
        refusal: 'clipboard-read',
      },
    },
    {
      ...base,
      name: `paste.${chrome}.read-refused-replaced`,
      state: 'editable',
      role: 'control',
      expected: 'dropped-silently',
      // A refused read after another open shows no refusal on the workbook that replaced it.
      steps: [FOCUS_GRID, RESET, press, { k: 'reload', as: 'reloaded' }, REJECT],
      want: { reloaded: 'ready', settled: '1', clipReads: 1, edits: 0, refusal: null },
    },
    {
      ...base,
      name: `paste.${chrome}.selection-round-trip`,
      state: 'editable',
      role: 'positive',
      expected: 'pasted-once',
      // The selection moves away and back while the read waits: it is the selection of the press.
      steps: [
        FOCUS_GRID,
        RESET,
        press,
        { k: 'editor', op: 'select', as: 'away' },
        { k: 'editor', op: 'home', as: 'back' },
        RESOLVE,
      ],
      want: {
        away: 'true',
        back: 'true',
        settled: '1',
        edits: 1,
        content: CLIP_TEXT,
        active: 'A1',
        refusal: null,
      },
    },
    {
      ...base,
      name: `paste.${chrome}.stale-mode-round-trip`,
      state: 'editable',
      role: 'control',
      expected: 'refused-stale-revision',
      // View mode and back while the read waits: the mode is the same, and the paste is refused.
      steps: [
        FOCUS_GRID,
        RESET,
        press,
        { k: 'editor', op: 'view', as: 'view' },
        { k: 'editor', op: 'edit', as: 'edit' },
        RESOLVE,
      ],
      want: {
        view: 'true',
        edit: 'true',
        settled: '1',
        edits: 0,
        content: '1',
        refusal: 'stale-revision',
      },
    },
    {
      ...base,
      name: `paste.${chrome}.stale-copy-escape`,
      state: 'editable',
      role: 'control',
      expected: 'refused-stale-revision',
      // The copy key of the grid and Escape while the read waits: no copy is pending before or
      // after, and the paste is refused all the same.
      steps: [
        FOCUS_GRID,
        RESET,
        press,
        FOCUS_GRID,
        { k: 'press', key: 'Control+c' },
        { k: 'press', key: 'Escape' },
        RESOLVE,
      ],
      want: { settled: '1', copies: 1, edits: 0, content: '1', refusal: 'stale-revision' },
    },
    // Shift+F10 in an open cell edit goes to the cell editor: the context menu has no draft case.
    ...(chrome === 'context' ? [] : [staleDraft, keepsFocus, barSame, barComposition]),
    {
      ...base,
      mode: 'view',
      name: `paste.${chrome}.view-disabled`,
      state: 'read-only',
      role: 'positive',
      expected: 'disabled',
      steps: [FOCUS_GRID, RESET, press, RESOLVE],
      want: { settled: '0', clipReads: 0, held: 0, edits: 0, changes: 0, content: '1' },
    },
  ];
}

/** The Copy and Cut cases of one route: `slot` is `copy` or `cut`. */
function copyCases(chrome: RouteChrome, slot: 'copy' | 'cut', subject: SubjectKey): RouteCase[] {
  const base = {
    mode: 'edit',
    chrome,
    subjects: { react: subject, vue: subject },
  } as const;
  const press: RouteStep = { k: 'click', target: chrome, slot: `edit.${slot}` };
  const paste: RouteStep = { k: 'click', target: chrome };
  const home: RouteStep = { k: 'editor', op: 'home' };
  const cut = slot === 'cut';
  return [
    {
      ...base,
      name: `${slot}.${chrome}.writes`,
      state: 'editable',
      role: 'positive',
      expected: 'copied-once',
      steps: [FOCUS_GRID, RESET, press],
      want: { focused: 'true', writes: 1, written: '1', edits: 0, refusal: null, active: 'A1' },
    },
    {
      ...base,
      name: `${slot}.${chrome}.then-paste`,
      state: 'editable',
      role: 'positive',
      expected: cut ? 'cut-moved' : 'copy-pasted',
      // Paste of the same text while the outline shows takes the copy: a cut moves its cell.
      steps: [
        FOCUS_GRID,
        press,
        { k: 'editor', op: 'select' },
        RESET,
        paste,
        resolveWith('1'),
        { k: 'editor', op: 'home', as: 'home' },
      ],
      want: { settled: '1', edits: 1, refusal: null, home: 'true', content: cut ? '' : '1' },
    },
    {
      ...base,
      book: 'pair',
      name: `${slot}.${chrome}.after-paste-press`,
      state: 'editable',
      role: 'control',
      expected: 'refused-stale-revision',
      // A copy or a cut on another sheet after the press of Paste, back on the sheet of the
      // press: the paste must not take it, and a cut keeps its cell.
      steps: [
        FOCUS_GRID,
        RESET,
        paste,
        { k: 'sheet', index: 1 },
        press,
        { k: 'sheet', index: 0, as: 'back' },
        resolveWith('3'),
        { k: 'refusal', as: 'refused' },
        { k: 'sheet', index: 1 },
        home,
      ],
      want: {
        back: 'true',
        settled: '1',
        written: '3',
        edits: 0,
        refused: 'stale-revision',
        sheet: 1,
        content: '3',
      },
    },
    {
      ...base,
      name: `${slot}.${chrome}.write-refused`,
      state: 'editable',
      role: 'control',
      expected: 'refused-clipboard-write',
      // The browser refuses the write: the refusal says so, and the copy or cut ends, so a
      // later Paste of the same text pastes typed values and a cut moves nothing.
      steps: [
        FOCUS_GRID,
        { k: 'clip', op: 'fail-writes' },
        RESET,
        press,
        { k: 'refusal', as: 'refused' },
        { k: 'editor', op: 'select' },
        paste,
        resolveWith('1'),
        { k: 'editor', op: 'home', as: 'home' },
      ],
      want: { refused: 'clipboard-write', written: null, settled: '1', edits: 1, content: '1' },
    },
    ...(cut ? heldCutCases(chrome, base, press, paste) : lateFailureCases(chrome, base, press)),
    {
      ...base,
      mode: 'view',
      name: `${slot}.${chrome}.view`,
      state: 'read-only',
      role: 'positive',
      expected: cut ? 'disabled' : 'copied-once',
      steps: [FOCUS_GRID, RESET, press],
      want: cut
        ? { copies: 0, writes: 0, edits: 0, content: '1' }
        : { writes: 1, written: '1', edits: 0, content: '1' },
    },
  ];
}

type CopyBase = Pick<RouteCase, 'mode' | 'chrome' | 'subjects'>;
const HOLD: RouteStep = { k: 'clip', op: 'hold-writes' };

/**
 * The cases of a cut whose write of the page clipboard waits. A Paste of its text while the write
 * runs is refused, and the cut moves nothing; after the write ended well, the Paste moves it.
 * Two checks refuse that Paste: the read must hold the write that ran at the press
 * (`readHolds`), and the paste never takes a cut whose write runs or failed (`tokenWritten`).
 * Each one alone keeps the control refused, so the control fails only without both.
 */
function heldCutCases(
  chrome: RouteChrome,
  base: CopyBase,
  cut: RouteStep,
  paste: RouteStep
): RouteCase[] {
  const away: RouteStep = { k: 'editor', op: 'select' };
  const home: RouteStep = { k: 'editor', op: 'home', as: 'home' };
  return [
    {
      ...base,
      name: `cut.${chrome}.paste-while-write-runs`,
      state: 'editable',
      role: 'control',
      expected: 'refused-stale-revision',
      steps: [
        FOCUS_GRID,
        HOLD,
        RESET,
        cut,
        away,
        paste,
        resolveWith('1'),
        { k: 'refusal', as: 'refused' },
        { k: 'clip', op: 'end-writes', as: 'ended' },
        home,
      ],
      want: { refused: 'stale-revision', ended: '1', settled: '1', edits: 0, content: '1' },
    },
    {
      ...base,
      name: `cut.${chrome}.paste-after-write-ends`,
      state: 'editable',
      role: 'positive',
      expected: 'cut-moved',
      steps: [
        FOCUS_GRID,
        HOLD,
        RESET,
        cut,
        { k: 'clip', op: 'end-writes', as: 'ended' },
        away,
        paste,
        resolveWith('1'),
        home,
      ],
      want: { ended: '1', written: '1', settled: '1', edits: 1, refusal: null, content: '' },
    },
  ];
}

/**
 * The cases of a copy whose write fails after the command returned: the refusal shows at the
 * revision and cell edit of the copy, and a later cell edit keeps its own state.
 */
function lateFailureCases(chrome: RouteChrome, base: CopyBase, copy: RouteStep): RouteCase[] {
  const fail: RouteStep = { k: 'clip', op: 'fail-held', as: 'failed' };
  return [
    {
      ...base,
      name: `copy.${chrome}.late-failure-refused`,
      state: 'editable',
      role: 'positive',
      expected: 'refused-clipboard-write',
      steps: [FOCUS_GRID, HOLD, RESET, copy, fail],
      want: { failed: '1', written: null, edits: 0, editing: false, refusal: 'clipboard-write' },
    },
    {
      ...base,
      name: `copy.${chrome}.late-failure-keeps-draft`,
      state: 'editable',
      role: 'control',
      expected: 'draft-kept',
      steps: [FOCUS_GRID, HOLD, RESET, copy, FOCUS_GRID, { k: 'press', key: 'x' }, fail],
      want: { failed: '1', edits: 0, editing: true, editText: 'x', refusal: null },
    },
  ];
}

export const CLIPBOARD_CASES: readonly RouteCase[] = ROUTES.flatMap((r) => [
  ...pasteCases(r.chrome, r.subjects.paste),
  ...copyCases(r.chrome, 'copy', r.subjects.copy),
  ...copyCases(r.chrome, 'cut', r.subjects.cut),
]);
