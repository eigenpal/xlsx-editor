// The cases of the command checks. Each runs in a real mounted adapter (`page/`) in a headless
// browser (`browser-checks.ts`), with the real keyboard. A case lists its steps and what it must
// read at the end. A step with `as` records its result token under that name. Every case also
// requires a mounted editor and no page error.
//
// The counters (`instrument.ts`): `commands` counts the calls of `runToolbarCommand`,
// `stateReads` the reads of the number format list state in `pickKeeps`, and `styleReads` the
// reads of the workbook's number formats in `slotPatch`. `edits` counts the workbook revisions
// after the `reset` step, and `saves` the deliveries to `onSave`.
//
// The states of each subject:
// - `active`: the site runs its command. The save key of the menu bar or the toolbar runs
//   `file.save`, which delivers the bytes and reads neither reader: the static path to the reads
//   is a value slot's, and the save never takes it. `execute` of the hook runs a pick of the
//   number format list, which reads the list state and, for a built-in id, the workbook's
//   number formats.
// - `inactive`: the site is mounted and bound, and the editor takes edits and selection through
//   other routes. The site runs no command, and neither reader is read.
// A `control` case proves a near miss: a modified key, a key outside the editor, a root with no
// `onSave`, a refused pick in view mode, or a value that the list does not have.

import type { SubjectState } from '../../action-inventory/index.ts';
import type { BookKey, Observation } from './evidence.ts';
import type { CommandReader, CommandSite } from './subjects.ts';
import type { Step } from './page/probe.ts';

export type CaseStep = Step & { readonly as?: string };

export interface CommandCase {
  /** The check ID after `commands.<adapter>.`. */
  readonly name: string;
  readonly site: CommandSite;
  /** The readers whose subjects the case verifies. */
  readonly readers: readonly CommandReader[];
  readonly state: SubjectState;
  readonly role: 'positive' | 'control';
  readonly expected: string;
  readonly book: BookKey;
  readonly mode: 'edit' | 'view';
  /** Whether the root gets `onSave`. Only for the `menu` and `toolbar` sites. */
  readonly save: boolean;
  readonly steps: readonly CaseStep[];
  readonly want: Observation;
}

const BOTH: readonly CommandReader[] = ['state', 'styles'];
const FOCUS: CaseStep = { k: 'focusGrid', as: 'focused' };
const RESET: CaseStep = { k: 'reset' };
const SETTLE: CaseStep = { k: 'settle', as: 'settled' };
const SAVE_KEY: CaseStep = { k: 'press', key: 'Control+s' };
const press = (key: string): CaseStep => ({ k: 'press', key });
const execute = (value: string, as: string): CaseStep => ({ k: 'execute', value, as });
/** No command ran, and neither reader was read. */
const NO_COMMAND = { commands: 0, stateReads: 0, styleReads: 0, saves: 0 } as const;
/** One command ran, and it read neither reader. */
const SAVE_ONLY = { commands: 1, stateReads: 0, styleReads: 0 } as const;

/** The cases of the save key of one root. */
function saveKeyCases(site: 'menu' | 'toolbar'): CommandCase[] {
  const base = { site, readers: BOTH, book: 'first', mode: 'edit', save: true } as const;
  return [
    {
      ...base,
      name: `${site}.save-key.saves`,
      state: 'active',
      role: 'positive',
      expected: 'saved-once',
      steps: [FOCUS, RESET, SAVE_KEY, SETTLE],
      want: {
        focused: 'true',
        settled: 'saved',
        saves: 1,
        savedPk: true,
        savedLatest: true,
        edits: 0,
        refusal: null,
        ...SAVE_ONLY,
      },
    },
    {
      ...base,
      name: `${site}.save-key.commits-edit`,
      state: 'active',
      role: 'positive',
      expected: 'saved-with-edit',
      // The key in an open cell edit: the save commits the edit, and the bytes hold it.
      steps: [FOCUS, RESET, { k: 'type', text: '7' }, SAVE_KEY, SETTLE],
      want: {
        settled: 'saved',
        saves: 1,
        savedLatest: true,
        editing: false,
        content: '7',
        edits: 1,
        ...SAVE_ONLY,
      },
    },
    {
      ...base,
      name: `${site}.save-key.view-mode`,
      state: 'active',
      role: 'positive',
      expected: 'saved-in-view',
      mode: 'view',
      steps: [FOCUS, RESET, SAVE_KEY, SETTLE],
      want: { settled: 'saved', saves: 1, savedLatest: true, edits: 0, ...SAVE_ONLY },
    },
    {
      ...base,
      name: `${site}.save-key.shifted`,
      state: 'active',
      role: 'control',
      expected: 'modified-ignored',
      steps: [FOCUS, RESET, press('Control+Shift+s'), SETTLE],
      want: { settled: 'none', edits: 0, ...NO_COMMAND },
    },
    {
      ...base,
      name: `${site}.save-key.idle`,
      state: 'inactive',
      role: 'positive',
      expected: 'no-command',
      // An edit, a move and a selection: the bound key never runs.
      steps: [
        FOCUS,
        RESET,
        { k: 'type', text: '7' },
        press('Enter'),
        press('ArrowRight'),
        { k: 'select', col: 0, as: 'selected' },
        SETTLE,
      ],
      want: { selected: 'true', settled: 'none', edits: 1, ...NO_COMMAND },
    },
    {
      ...base,
      name: `${site}.save-key.outside`,
      state: 'inactive',
      role: 'control',
      expected: 'outside-ignored',
      steps: [{ k: 'outside', as: 'outside' }, RESET, SAVE_KEY, SETTLE],
      want: { outside: 'true', settled: 'none', edits: 0, ...NO_COMMAND },
    },
    {
      ...base,
      name: `${site}.save-key.no-receiver`,
      state: 'inactive',
      role: 'control',
      expected: 'unbound',
      save: false,
      steps: [FOCUS, RESET, SAVE_KEY, SETTLE],
      want: { focused: 'true', settled: 'none', edits: 0, ...NO_COMMAND },
    },
  ];
}

const HOOK_BASE = { site: 'hook', book: 'first', mode: 'edit', save: false } as const;
const HOME: CaseStep = { k: 'select', col: 0, as: 'home' };

/** The cases of `execute` of `useEditorCommand('number.format')`. */
const HOOK_CASES: readonly CommandCase[] = [
  {
    ...HOOK_BASE,
    name: 'hook.percent-applied',
    readers: ['styles'],
    state: 'active',
    role: 'positive',
    expected: 'format-id-written',
    // Percent names built-in id 10, which the workbook does not define: the id is written.
    steps: [HOME, RESET, execute('percent', 'executed')],
    want: {
      home: 'true',
      executed: 'true',
      edits: 1,
      formatId: 10,
      refusal: null,
      commands: 1,
      stateReads: 1,
      styleReads: 1,
    },
  },
  {
    ...HOOK_BASE,
    name: 'hook.percent-redefined',
    readers: ['styles'],
    state: 'active',
    role: 'positive',
    expected: 'format-code-written',
    book: 'redefined',
    // The workbook gives id 10 another code: the pick writes the built-in code as a format of
    // the workbook, so the cell shows Percent.
    steps: [HOME, RESET, execute('percent', 'executed')],
    want: {
      executed: 'true',
      edits: 1,
      formatCustom: true,
      formatCode: '0.00%',
      commands: 1,
      styleReads: 1,
    },
  },
  {
    ...HOOK_BASE,
    name: 'hook.not-a-choice',
    readers: ['styles'],
    state: 'active',
    role: 'control',
    expected: 'refused-bad-value',
    // A value that the list does not have: the toolbar refuses it (`bad-format`) in the result
    // only, so the editor keeps no refusal, and no number format of the workbook is read.
    steps: [HOME, RESET, execute('not-a-choice', 'executed')],
    want: { executed: 'false', edits: 0, refusal: null, commands: 1, styleReads: 0 },
  },
  {
    ...HOOK_BASE,
    name: 'hook.kept-pick',
    readers: ['state'],
    state: 'active',
    role: 'positive',
    expected: 'pick-kept',
    // The list state is enabled and the cell shows Percent: the pick writes nothing.
    steps: [HOME, execute('percent', 'first'), RESET, execute('percent', 'second')],
    want: {
      first: 'true',
      second: 'true',
      edits: 0,
      formatId: 10,
      commands: 1,
      stateReads: 1,
      styleReads: 0,
    },
  },
  {
    ...HOOK_BASE,
    name: 'hook.kept-pick-view',
    readers: ['state'],
    state: 'active',
    role: 'control',
    expected: 'refused-view-mode',
    // In view mode the list state is disabled: the same pick is refused, never kept.
    steps: [
      HOME,
      execute('percent', 'first'),
      { k: 'mode', mode: 'view', as: 'view' },
      RESET,
      execute('percent', 'second'),
    ],
    want: {
      first: 'true',
      view: 'true',
      second: 'false',
      refusal: 'view-mode',
      edits: 0,
      commands: 1,
      stateReads: 1,
    },
  },
  {
    ...HOOK_BASE,
    name: 'hook.idle',
    readers: BOTH,
    state: 'inactive',
    role: 'positive',
    expected: 'no-command',
    steps: [FOCUS, RESET, { k: 'type', text: '7' }, press('Enter'), HOME],
    want: { home: 'true', edits: 1, hookEnabled: true, ...NO_COMMAND },
  },
  {
    ...HOOK_BASE,
    name: 'hook.idle-view',
    readers: BOTH,
    state: 'inactive',
    role: 'positive',
    expected: 'no-command-view',
    mode: 'view',
    steps: [FOCUS, RESET, { k: 'select', col: 1, as: 'moved' }, HOME],
    want: { moved: 'true', home: 'true', edits: 0, hookEnabled: false, ...NO_COMMAND },
  },
];

export const COMMAND_CASES: readonly CommandCase[] = [
  ...saveKeyCases('menu'),
  ...saveKeyCases('toolbar'),
  ...HOOK_CASES,
];
