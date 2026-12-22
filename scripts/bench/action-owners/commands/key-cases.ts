// The grid key cases: Home, End and Mod+Home (`packages/core/src/editor/grid-keys.ts`) on a sheet
// with a frozen row and column (`frozen`, `evidence.ts`), and one key for each site of the key
// table that the inventory cannot name (`subjects.ts`). End goes to the last cell of the row that
// holds content, and stays in an empty row. Mod+Home goes to A1 and scrolls the pane after the
// frozen band back to its start. Home does that for the columns only. All are taken from the
// browser (`prevented`), whose own End scrolls the grid and leaves the active cell behind. No key
// writes the workbook, so view mode moves too.
//
// Each `want` was written from the key table of the documentation
// (`packages/react/docs/toolbar-and-keyboard.md`), not from a run.

import type { RouteCase, RouteStep } from './route-cases.ts';

const FOCUS_GRID: RouteStep = { k: 'focusGrid', as: 'focused' };
const RESET: RouteStep = { k: 'reset' };
const HOME: RouteStep = { k: 'editor', op: 'home' };
const B1: RouteStep = { k: 'editor', op: 'select' };
const SCROLL: RouteStep = { k: 'scroll', as: 'scrolled' };
const press = (key: string): RouteStep => ({ k: 'press', key });

const MODES = [
  { mode: 'edit', state: 'editable', prefix: '' },
  { mode: 'view', state: 'read-only', prefix: 'view-' },
] as const;

const END = { subjects: { react: 'gridEnd', vue: 'gridEnd' }, book: 'frozen' } as const;
const START = { subjects: { react: 'gridStart', vue: 'gridStart' }, book: 'frozen' } as const;

export const KEY_CASES: readonly RouteCase[] = [
  ...MODES.flatMap(({ mode, state, prefix }): RouteCase[] => [
    {
      ...END,
      mode,
      state,
      name: `keys.${prefix}end-last-content`,
      role: 'positive',
      expected: 'last-content',
      steps: [FOCUS_GRID, HOME, press('ArrowDown'), RESET, press('End')],
      want: { focused: 'true', active: 'C2', prevented: true, atStart: true, edits: 0 },
    },
    {
      ...START,
      mode,
      state,
      name: `keys.${prefix}mod-home-start`,
      role: 'positive',
      expected: 'sheet-start',
      steps: [FOCUS_GRID, B1, SCROLL, RESET, press('Control+Home')],
      want: { scrolled: 'true', active: 'A1', prevented: true, atStart: true, edits: 0 },
    },
  ]),
  {
    ...END,
    mode: 'edit',
    state: 'editable',
    name: 'keys.end-empty-row-stays',
    role: 'control',
    expected: 'stays',
    steps: [FOCUS_GRID, B1, press('ArrowDown'), press('ArrowDown'), RESET, press('End')],
    // The page gives the grid no height, so the arrows scroll it: no claim about the scroll here.
    want: { active: 'B3', prevented: true, edits: 0 },
  },
  {
    ...START,
    mode: 'edit',
    state: 'editable',
    name: 'keys.mod-home-from-a1',
    role: 'control',
    expected: 'sheet-start',
    // The active cell does not move, and the scroll still does.
    steps: [FOCUS_GRID, HOME, SCROLL, RESET, press('Control+Home')],
    want: { scrolled: 'true', active: 'A1', prevented: true, atStart: true, edits: 0 },
  },
  {
    subjects: { react: 'gridKeyMove', vue: 'gridKeyMove' },
    book: 'frozen',
    mode: 'edit',
    state: 'active',
    name: 'keys.arrow-moves',
    role: 'positive',
    expected: 'moved',
    steps: [FOCUS_GRID, HOME, RESET, press('ArrowRight')],
    want: { active: 'B1', prevented: true, edits: 0 },
  },
  {
    subjects: { react: 'gridKeyMove', vue: 'gridKeyMove' },
    book: 'frozen',
    mode: 'edit',
    state: 'active',
    name: 'keys.home-row-start',
    role: 'positive',
    expected: 'row-start',
    // B1 is in the frozen row, so the rows keep their scroll.
    steps: [FOCUS_GRID, B1, SCROLL, RESET, press('Home')],
    want: {
      scrolled: 'true',
      active: 'A1',
      prevented: true,
      columnsAtStart: true,
      rowsAtStart: false,
      edits: 0,
    },
  },
  {
    subjects: { react: 'gridKeyHost', vue: 'gridKeyHost' },
    book: 'frozen',
    mode: 'edit',
    state: 'active',
    name: 'keys.mod-end-last-cell',
    role: 'positive',
    expected: 'last-cell',
    steps: [FOCUS_GRID, HOME, RESET, press('Control+End')],
    want: { active: 'C2', prevented: true, edits: 0 },
  },
];
