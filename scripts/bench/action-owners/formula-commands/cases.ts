// The fixed checks of the commands that act while a formula edit is open, with their expected
// observations. Every expected answer is written here before a run, from the documented behavior
// (`packages/react/docs/editing-cells.md`, "Add a range to a formula", and
// `packages/core/src/editor/editor-instance.ts`): Undo takes a picked reference out of the open
// formula and Redo puts it back, with no change of the workbook; `focus` leaves the keyboard in
// the field of the open edit; a formula that waits for a reference refuses the rename of a sheet
// by a double-click; and in view mode, Undo, Redo and a rename are disabled. A right press on a tab
// shows its sheet and opens the menu of the tab, but no menu opens over a formula that takes cells of
// that sheet: the next pick is a cell there (`work-sheet-prefix`, Part 1, 18.17.2.3).
//
// The workbook has two worksheets (ECMA-376 Part 1, 18.2.19, `CT_Sheet`), built by the
// repository's fixture builder: the same bytes on every run. In the first one, column B and C
// hold numbers (18.3.1.4, `CT_Cell`). A1 has number format id 2, whose code is `0.00` (18.8.30,
// `CT_NumFmt`), in a cell format with no `applyNumberFormat` (18.8.45, `CT_Xf`), so a pick that
// writes the same format again gives A1 a new cell format. The workbook defines id 10, whose
// built-in code is `0.00%`, with another code, which B1 shows. So a pick of Percent must write the
// code.
//
// A draft is the text of the open edit, its caret, and the focus: `bar` for the formula bar,
// `cell` for the cell editor, `grid`, `name` for the field of a rename, `menu` for the menu of a tab,
// or `other`.

import { buildXlsx, c, row } from '../../../fixtures/builder.ts';
import type { SubmenuCheck } from '../submenu/cases.ts';
import type { Runtime } from '../submenu/subjects.ts';
import { ordered } from '../toolbar-focus/cases.ts';
import type { Fault } from './faults.ts';
import { RUNTIMES } from './subjects.ts';

/** The start of a formula whose next argument comes from a pick of B2. */
export const START = '=SUM(';
export const PICKED = `${START}B2`;
/** The same formula with its closing parenthesis. */
export const TOTAL = `${PICKED})`;
/** A formula whose caret stands in an empty argument, and one that waits for nothing. */
export const EMPTY_ARGUMENT = '=SUM(B2,)';
export const COMPLETE = '=B2*2';
export const TWO_CELLS = '=SUM(B2,C2)';
/** A formula with no picked reference, and a value. */
export const TYPED = '=1';
export const VALUE = '7';
/**
 * A formula with one parenthesis too many, which takes no reference at its end. The expected text of
 * its check holds it, so it is not in `runInput`: the input of the other checks stays the same.
 */
export const BROKEN = `${TOTAL})`;
export const SHEETS = ['Costs', 'Other'] as const;

export function formulaBook(): Uint8Array {
  const line = (n: number) => row(n, [c(`B${n}`, n), c(`C${n}`, n * 10)]);
  return buildXlsx({
    sheets: [
      {
        name: SHEETS[0],
        headings: true,
        rows:
          row(1, [c('A1', 1, { s: 1 }), c('B1', 1, { s: 2 }), c('C1', 10)]) +
          [2, 3, 4, 5].map(line).join(''),
      },
      { name: SHEETS[1], headings: true, rows: row(1, [c('A1', 1)]) },
    ],
    styles: {
      numFmts: ['<numFmt numFmtId="10" formatCode="0.0%"/>'],
      cellXfs: [
        '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0"/>',
        '<xf numFmtId="10" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>',
      ],
    },
  });
}

/** What a run depends on beside the source. */
export const runInput = () => ({
  START,
  PICKED,
  TOTAL,
  EMPTY_ARGUMENT,
  COMPLETE,
  TWO_CELLS,
  TYPED,
  VALUE,
  SHEETS,
});

export type FormulaCheck = SubmenuCheck<Fault>;
type Row = Omit<FormulaCheck, 'check' | 'runtime' | 'subject'>;

const at = (text: string, focus: string, start = text.length, end = start) => ({
  text,
  caret: [start, end],
  focus,
});

const CORE: Readonly<Record<string, readonly Row[]>> = {
  state: [
    {
      // The cell shows the picked format and the list is enabled: the pick writes nothing.
      state: 'active',
      body: 'pick.kept',
      expected: { result: 'ok', edits: 0, format: [2, '0.00'] },
      faults: ['stateOff'],
    },
    {
      // The list is disabled in view mode: the same pick gives the refusal, never a kept pick.
      state: 'active',
      body: 'pick.view',
      expected: { result: 'view-mode', edits: 0, format: [2, '0.00'] },
      faults: ['stateAny'],
    },
    {
      // Undo and Redo of the slots step the open formula. Its changed text then makes the pick of
      // the shown format commit the formula and write the format: two edits.
      state: 'active',
      body: 'pick.formula',
      arg: 'A1=number',
      expected: {
        steps: [START, PICKED],
        before: 0,
        result: 'ok',
        edits: 2,
        content: TOTAL,
        format: [2, '0.00'],
      },
      faults: ['noStep', 'keepChanged'],
    },
  ],
  styles: [
    {
      // Id 10 of the workbook has another code, so the pick writes the code of Percent.
      state: 'active',
      body: 'pick.applies',
      expected: { result: 'ok', edits: 1, format: ['custom', '0.00%'] },
      faults: ['noStyles'],
    },
    {
      // The saved workbook opens with the picked format, and keeps its own code for id 10.
      state: 'active',
      body: 'pick.saved',
      expected: { result: 'ok', format: ['custom', '0.00%'], own: [10, '0.0%'] },
      faults: ['noStyles'],
    },
    {
      state: 'active',
      body: 'pick.formula',
      arg: 'D1=percent',
      expected: {
        steps: [START, PICKED],
        before: 0,
        result: 'ok',
        edits: 2,
        content: TOTAL,
        format: ['custom', '0.00%'],
      },
      faults: ['noStep', 'noStyles'],
    },
  ],
  focus: [
    {
      state: 'editable',
      body: 'focus.grid',
      expected: { from: ['other', 'bar'], to: ['grid', 'grid'], editing: false, edits: 0 },
      faults: ['noFocus'],
    },
    {
      state: 'editable',
      body: 'focus.cell',
      expected: { from: 'other', ...at(PICKED, 'cell'), edits: 0 },
      faults: ['noFocus', 'toGrid'],
    },
    {
      // The bar keeps the keyboard and its selected reference, so the next pick replaces it.
      state: 'editable',
      body: 'focus.bar',
      expected: { from: 'bar', ...at(TWO_CELLS, 'bar', 5, 7), edits: 0, next: '=SUM(B4,C2)' },
      faults: ['noBar', 'toGrid'],
    },
  ],
};

const ON_OFF = ['on', 'off'];
const OFF_ON = ['off', 'on'];
const OFF = ['off', 'off'];

/** One step of the open formula from the menu: the rows before it, the draft, the rows after. */
const undone = (where: string) => ({
  rows: ON_OFF,
  closed: true,
  ...at(START, where),
  next: OFF_ON,
  edits: 0,
});
const redone = (where: string) => ({
  rows: OFF_ON,
  closed: true,
  ...at(PICKED, where),
  next: ON_OFF,
  edits: 0,
});
/** A disabled row: it says why, and a press on it changes nothing and leaves the menu open. */
const refused = { reason: true, open: true, refusal: null };

/** The draft of a formula whose one reference is a pick. */
const PICKED_ONE = '=B2';
/** Rename, Delete, Move left and Move right: the last sheet has no place on its right. */
const ROWS_OF = [
  ['on', 'on', 'off', 'on'],
  ['on', 'on', 'on', 'off'],
];
const OFF_ROWS = ['off', 'off', 'off', 'off'];
/** The open menu of the tab of `sheet`, in place of the menu of the page. */
const opened = (sheet: 0 | 1, rows: readonly string[] = ROWS_OF[sheet]!) => ({
  sheet,
  name: null,
  page: false,
  rows,
  focus: 'menu',
});

const HOST: Readonly<Record<string, readonly Row[]>> = {
  undo: [
    {
      state: 'editable',
      body: 'step.press',
      arg: 'bar',
      expected: undone('bar'),
      faults: ['noPress', 'noStep', 'noHistory', 'noBar', 'toGrid'],
    },
    {
      state: 'editable',
      body: 'step.press',
      arg: 'cell',
      expected: undone('cell'),
      faults: ['noPress', 'noStep', 'noHistory', 'toGrid'],
    },
    {
      // The keyboard goes to the menu and comes back to the field of the formula.
      state: 'editable',
      body: 'step.keys',
      arg: 'bar',
      expected: undone('bar'),
      faults: ['noPress', 'noStep', 'noHistory', 'toGrid'],
    },
    {
      // Without an open edit, the row steps the history of the workbook.
      state: 'editable',
      body: 'step.saved',
      expected: { rows: ON_OFF, contents: [VALUE, ''], focus: 'grid', next: OFF_ON },
      faults: ['noPress'],
    },
    {
      // The formula has no step left: Undo does not cancel the edit.
      state: 'editable',
      body: 'step.none',
      expected: { rows: OFF_ON, ...refused, draft: START, edits: 0 },
      faults: ['noHistory', 'anyRow'],
    },
    {
      state: 'read-only',
      body: 'step.view',
      expected: { rows: OFF, ...refused, content: COMPLETE, edits: 1 },
      faults: ['modeKept', 'anyRow'],
    },
  ],
  redo: [
    {
      state: 'editable',
      body: 'step.press',
      arg: 'bar',
      expected: redone('bar'),
      faults: ['noPress', 'noStep', 'noHistory', 'noBar', 'toGrid'],
    },
    {
      state: 'editable',
      body: 'step.press',
      arg: 'cell',
      expected: redone('cell'),
      faults: ['noPress', 'noStep', 'noHistory', 'toGrid'],
    },
    {
      state: 'editable',
      body: 'step.keys',
      arg: 'bar',
      expected: redone('bar'),
      faults: ['noPress', 'noStep', 'noHistory', 'toGrid'],
    },
    {
      state: 'editable',
      body: 'step.saved',
      expected: { rows: OFF_ON, contents: ['', VALUE], focus: 'grid', next: ON_OFF },
      faults: ['noPress'],
    },
    {
      // Typed text has no redo step, and Redo must not commit it.
      state: 'editable',
      body: 'step.none',
      expected: { rows: ON_OFF, ...refused, draft: TYPED, edits: 0 },
      faults: ['anyRow'],
    },
    {
      state: 'read-only',
      body: 'step.view',
      expected: { rows: OFF, ...refused, content: '', edits: 2 },
      faults: ['modeKept', 'anyRow'],
    },
  ],
  tab: [
    {
      state: 'editable',
      body: 'tab.renames',
      expected: { sheet: 1, name: SHEETS[1], focus: 'name', edits: 0 },
      faults: ['noDouble'],
    },
    {
      state: 'editable',
      body: 'tab.commits',
      expected: { sheet: 1, name: SHEETS[1], focus: 'name', edits: 1, content: COMPLETE },
      faults: ['noDouble'],
    },
    {
      // The first click shows the other sheet for the next pick. The double-click renames nothing, and
      // commits nothing.
      state: 'editable',
      body: 'tab.waits',
      arg: 'bar',
      expected: { sheet: 1, name: null, ...at('=B2', 'bar'), refusal: 'edit-pending', edits: 0 },
      faults: ['noWait', 'noBar'],
    },
    {
      state: 'editable',
      body: 'tab.waits',
      arg: 'cell',
      expected: { sheet: 1, name: null, ...at('=B2', 'cell'), refusal: 'edit-pending', edits: 0 },
      faults: ['noWait', 'toGrid'],
    },
    {
      // The tab of the shown sheet: only the double-click finds the formula that waits.
      state: 'editable',
      body: 'tab.waits-shown',
      expected: {
        sheet: 0,
        name: null,
        ...at(EMPTY_ARGUMENT, 'bar', EMPTY_ARGUMENT.length - 1),
        refusal: 'edit-pending',
        edits: 0,
      },
      faults: ['noWait'],
    },
    {
      state: 'read-only',
      body: 'tab.view',
      expected: { sheet: 1, name: null, focus: 'grid', reason: true, edits: 0 },
      faults: ['anyRename', 'modeKept'],
    },
    {
      // View mode committed the formula. The double-click on the shown tab changes nothing.
      state: 'read-only',
      body: 'tab.view-formula',
      expected: { sheet: 0, name: null, reason: true, content: COMPLETE, edits: 1 },
      faults: ['anyRename', 'modeKept'],
    },
  ],
  'tab-menu': [
    {
      // The menu takes the keyboard, and Escape gives it back to the grid.
      state: 'editable',
      body: 'menu.opens',
      expected: { ...opened(1), back: 'grid', edits: 0 },
      faults: ['noMenu', 'pageMenu'],
    },
    {
      state: 'editable',
      body: 'menu.commits',
      expected: { ...opened(1), back: 'bar', edits: 1, content: COMPLETE },
      faults: ['noMenu'],
    },
    // The sheet shows for the next pick, with no menu over it. The field keeps the keyboard.
    ...(['bar', 'cell'] as const).map((arg): Row => ({
      state: 'editable',
      body: 'menu.picks',
      arg,
      expected: {
        sheet: 1,
        name: null,
        page: false,
        rows: [],
        ...at(PICKED_ONE, arg),
        next: `=${SHEETS[1]}!A1`,
        edits: 0,
      },
      faults: ['overDraft', 'pageMenu'],
    })),
    // The tab of the formula shows its sheet again. The menu there leaves the formula open.
    ...(['bar', 'cell'] as const).map((arg): Row => ({
      state: 'editable',
      body: 'menu.home',
      arg,
      expected: { ...opened(0), draft: PICKED_ONE, back: at(PICKED_ONE, arg), edits: 0 },
      faults: ['noMenu'],
    })),
    {
      // The refused formula keeps its sheet and its reason.
      state: 'editable',
      body: 'menu.refused',
      expected: {
        sheet: 0,
        name: null,
        page: false,
        rows: [],
        ...at(BROKEN, 'bar'),
        refusal: 'unreadable-formula',
        edits: 0,
      },
      faults: ['anySheet'],
    },
    {
      // The press ends a rename whose name another sheet has. The reason stays in view.
      state: 'editable',
      body: 'menu.name-taken',
      expected: {
        sheet: 1,
        name: null,
        page: false,
        rows: [],
        focus: 'grid',
        refusal: 'sheet-name-taken',
        edits: 0,
      },
      faults: ['anyPress'],
    },
    {
      // The menu opens in view mode too, and each row says why it is disabled.
      state: 'read-only',
      body: 'menu.view',
      expected: { ...opened(1, OFF_ROWS), reasons: true, back: 'grid', edits: 0 },
      faults: ['noMenu', 'pageMenu', 'modeKept'],
    },
    {
      // View mode committed the formula, so the other sheet shows with its menu.
      state: 'read-only',
      body: 'menu.view-formula',
      expected: { ...opened(1, OFF_ROWS), reasons: true, content: COMPLETE, edits: 1 },
      faults: ['noMenu', 'modeKept'],
    },
  ],
};

const slug = (text: string) => text.toLowerCase().replace('=', '-');

/** The checks of one runtime. */
export const checksOf = (runtime: Runtime): FormulaCheck[] =>
  Object.entries(runtime === 'core' ? CORE : HOST).flatMap(([subject, rows]) =>
    rows.map((r) => ({
      ...r,
      expected: ordered(r.expected),
      check: ['formula-commands', runtime, subject, r.state, r.body.split('.')[1], r.arg]
        .flatMap((part) => (part === undefined ? [] : [slug(part)]))
        .join('.'),
      runtime,
      subject,
    }))
  );

/** Every check, for the tests. */
export const allChecks = (): FormulaCheck[] => RUNTIMES.flatMap(checksOf);
