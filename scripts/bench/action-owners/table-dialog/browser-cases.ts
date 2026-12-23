// The browser cases of the table dialog checks. `run.ts` runs each case in a real mounted React
// and Vue editor with its toolbar, menu bar and context menu, with the real pointer and keyboard.
// A case states the whole observation that it must give before it runs. A case can verify more
// than one route: a press of the toolbar button is a press of the `table.filter` slot and of the
// button part that renders it.
//
// Each route has an `editable` case that changes something, a control in which the same press must
// change nothing, and a `read-only` case. A change to view mode closes the dialog, because the
// `table.filter` slot then has no command (`TableDialogModel.#follow`). So no control is left to
// press, and the workbook keeps its bytes.
//
// A fault row runs a case again with a fault in the page. It must differ from the expected
// observation in each field of `differs`, or the check cannot detect that fault.

import type { SavedTable, BookKey } from './book.ts';

export type PageAdapter = 'react' | 'vue';
export const PAGE_ADAPTERS: readonly PageAdapter[] = ['react', 'vue'];

/** What one run gives, read from the page and from the saved bytes. */
export interface Observation extends SavedTable {
  /** Whether each press reached a visible control. */
  readonly pressed: boolean;
  /** The open dialog, by its kind. */
  readonly dialog: 'table' | 'numberFormat' | null;
  readonly view: 'list' | 'question' | null;
  /** The first six choices: `+` for a checked one, `-` for another, and `!` for a locked one. */
  readonly choices: string;
  /** The state of the box for every choice. */
  readonly all: 'checked' | 'mixed' | 'unchecked' | null;
  /** Whether the dialog shows an error. */
  readonly error: boolean;
  readonly focus: 'column' | 'question' | 'dialog' | 'menu' | 'grid' | 'other';
  /** The scroll offset of the choices, in whole CSS pixels. */
  readonly scroll: number;
  /** The workbook revisions and the refused commands since before the dialog opened. */
  readonly revisions: number;
  readonly rejections: number;
  /** Whether a cell edit is open. */
  readonly editing: boolean;
  /** Whether the saved bytes are the same as before the dialog opened. */
  readonly same: boolean;
}

export type Step =
  | { readonly do: 'toolbar' | 'menu' | 'context' | 'contextKey' | 'formats' }
  /** Open the number format list, change to view mode, and press its last item. */
  | { readonly do: 'formatsInView' }
  | { readonly do: 'type' | 'choice'; readonly text: string }
  /** A button of the dialog, by the end of its key in `dialogs.table` of the shared strings. */
  | { readonly do: 'button'; readonly key: string }
  | { readonly do: 'all' | 'apply' | 'close' | 'enter' | 'scrollEnd' | 'view' };

export type Site =
  | 'enter'
  | 'apply'
  | 'close'
  | 'all'
  | 'choice'
  | 'action'
  | 'dialogButton'
  | 'moreFormats'
  | 'toolbar'
  | 'menu'
  | 'context';

export type Fault = 'absent-consumer' | 'wrong-outcome' | 'mode-kept';

export interface BrowserCase {
  readonly name: string;
  readonly sites: readonly Site[];
  readonly state: 'editable' | 'read-only';
  readonly book: BookKey;
  /** The selected cell, 0-based. */
  readonly at: readonly [number, number];
  readonly steps: readonly Step[];
  readonly want: Observation;
}

/** The inventory routes of a site in one adapter. */
export function routeOf(adapter: PageAdapter, site: Site): string {
  const dialog = `pointer:${adapter}/TableDialog:click@`;
  switch (site) {
    case 'enter':
      return `key:${adapter}/TableDialog/onKeyDown:Enter?expr>model.apply()`;
    case 'apply':
      return `${dialog}button.xlsx-dialog__button>model.apply()`;
    case 'close':
      return `${dialog}button.xlsx-dialog__button>${adapter === 'react' ? '' : 'props.'}onClose`;
    case 'all':
      return `${dialog}input>inline`;
    case 'choice':
      return `${dialog}input>inline#2`;
    case 'action':
      return `pointer:${adapter}/${adapter === 'react' ? 'A' : 'a'}ctionButton:click@button.xlsx-dialog__button>inline`;
    case 'dialogButton':
      return `pointer:${adapter}/DialogButton:click@button>inline`;
    case 'moreFormats':
      return `pointer:${adapter}/MoreFormatsItem:click@button.xlsx-toolbar-list-more>inline`;
    case 'toolbar':
      return 'toolbar:table.filter';
    case 'menu':
      return 'menu:CHROME_MENUS/data:table.filter';
    case 'context':
      return 'menu:gridContextMenuEntries:table.filter';
  }
}
const ROWS = 'Bolt=4 Clamp=9 Anchor=2 Duct=7 Elbow=5 Fuse=1';
const LONG_ROWS = Array.from(
  { length: 60 },
  (_, i) => `Item ${String(i + 1).padStart(2, '0')}=${i + 1}`
).join(' ');
const SAVED: Readonly<Record<BookKey, SavedTable>> = {
  plain: { records: ROWS, hidden: '', criteria: '' },
  stock: { records: ROWS, hidden: '5', criteria: '' },
  filtered: { records: ROWS, hidden: '3 5 7', criteria: '1:Cold' },
  hidden: { records: ROWS, hidden: '2 3 4 5 6 7', criteria: '' },
  long: { records: LONG_ROWS, hidden: '', criteria: '' },
  list: { records: `${ROWS} undefined=28`, hidden: '5', criteria: '' },
  strings: { records: `${ROWS} undefined=28`, hidden: '5', criteria: '' },
};

const CLOSED = {
  pressed: true,
  dialog: null,
  view: null,
  choices: '',
  all: null,
  error: false,
  focus: 'grid',
  scroll: 0,
  revisions: 0,
  rejections: 0,
  editing: false,
  same: true,
} as const;
const LIST = { ...CLOSED, dialog: 'table', view: 'list', focus: 'column', all: 'checked' } as const;
const WROTE = { ...CLOSED, revisions: 1, same: false } as const;

const ITEM = [1, 0] as const;
const OUTSIDE = [0, 4] as const;
const OPEN: Step = { do: 'toolbar' };
const choice = (text: string): Step => ({ do: 'choice', text });
const button = (key: string): Step => ({ do: 'button', key });
const STOCK_ITEMS = 'Anchor+ Bolt+ Clamp+ Duct!+ Elbow+ Fuse+';

/**
 * The opening of the dialog from each of its places, with the control and the view mode case. A
 * press of a disabled row of the context menu leaves that menu open, with the keyboard.
 */
const OPENINGS: readonly BrowserCase[] = (
  [
    ['toolbar', ['toolbar', 'dialogButton'], 'grid'],
    ['menu', ['menu'], 'grid'],
    ['context', ['context'], 'menu'],
    ['contextKey', ['context'], 'menu'],
  ] as const
).flatMap(([place, sites, focus]): BrowserCase[] => [
  {
    name: `${place}.opens`,
    sites,
    state: 'editable',
    book: 'stock',
    at: ITEM,
    steps: [{ do: place }],
    want: { ...LIST, ...SAVED.stock, choices: STOCK_ITEMS },
  },
  {
    name: `${place}.outside`,
    sites,
    state: 'editable',
    book: 'stock',
    at: OUTSIDE,
    steps: [{ do: place }],
    want: { ...CLOSED, ...SAVED.stock, focus },
  },
  {
    name: `${place}.view`,
    sites,
    state: 'read-only',
    book: 'stock',
    at: ITEM,
    steps: [{ do: 'view' }, { do: place }],
    want: { ...CLOSED, ...SAVED.stock, focus },
  },
]);

const editable = (
  name: string,
  sites: readonly Site[],
  book: BookKey,
  steps: readonly Step[],
  want: Partial<Observation>,
  at: readonly [number, number] = ITEM
): BrowserCase => ({
  name,
  sites,
  state: 'editable',
  book,
  at,
  steps,
  want: { ...(want.dialog === null ? CLOSED : LIST), ...SAVED[book], ...want },
});

const DIALOG: readonly BrowserCase[] = [
  // The user clears one value and applies: the record hides, and one criterion is saved. The
  // value of the record that the file hides keeps its state.
  editable(
    'choice.filters',
    ['choice', 'apply'],
    'stock',
    [OPEN, choice('Bolt'), { do: 'apply' }],
    {
      ...WROTE,
      hidden: '2 5',
      criteria: '0:Anchor|Clamp|Duct|Elbow|Fuse',
    }
  ),
  editable('enter.filters', ['enter'], 'stock', [OPEN, choice('Bolt'), { do: 'enter' }], {
    ...WROTE,
    hidden: '2 5',
    criteria: '0:Anchor|Clamp|Duct|Elbow|Fuse',
  }),
  // A value with no record that can show does not change, so no filter can give an empty table.
  editable('choice.locked', ['choice'], 'stock', [OPEN, choice('Duct')], {
    choices: STOCK_ITEMS,
    focus: 'dialog',
  }),
  // The box for every value clears the list, and one value then shows one record.
  editable('all.clears', ['all'], 'stock', [OPEN, { do: 'all' }], {
    choices: 'Anchor- Bolt- Clamp- Duct!- Elbow- Fuse-',
    all: 'unchecked',
    focus: 'dialog',
  }),
  editable(
    'all.then-one',
    ['all', 'choice', 'apply'],
    'stock',
    [OPEN, { do: 'all' }, choice('Anchor'), { do: 'apply' }],
    { ...WROTE, hidden: '2 3 5 6 7', criteria: '0:Anchor' }
  ),
  // With no value that can show a record, that box is locked. It shows the stored state of the
  // values, and each value keeps it (`TableDialogView.all`).
  editable('all.locked', ['all'], 'hidden', [OPEN, { do: 'all' }], {
    choices: 'Anchor!+ Bolt!+ Clamp!+ Duct!+ Elbow!+ Fuse!+',
    focus: 'dialog',
  }),
  // No value is checked: the dialog stays open with an error, and nothing is written.
  editable('apply.no-choice', ['apply'], 'stock', [OPEN, { do: 'all' }, { do: 'apply' }], {
    choices: 'Anchor- Bolt- Clamp- Duct!- Elbow- Fuse-',
    all: 'unchecked',
    error: true,
    focus: 'dialog',
  }),
  editable('enter.no-choice', ['enter'], 'stock', [OPEN, { do: 'all' }, { do: 'enter' }], {
    choices: 'Anchor- Bolt- Clamp- Duct!- Elbow- Fuse-',
    all: 'unchecked',
    error: true,
    focus: 'dialog',
  }),
  editable('close.discards', ['close'], 'stock', [OPEN, choice('Bolt'), { do: 'close' }], CLOSED),
  // Complete records move: each item keeps its count.
  editable('action.sorts', ['action'], 'plain', [OPEN, button('ascending')], {
    ...WROTE,
    records: 'Anchor=2 Bolt=4 Clamp=9 Duct=7 Elbow=5 Fuse=1',
  }),
  // A filter is active, so the sort is off with its reason, and a press does nothing.
  editable('action.sort-filtered', ['action'], 'filtered', [OPEN, button('ascending')], {
    choices: 'Anchor+ Bolt+ Clamp!+ Duct!+ Elbow+ Fuse!+',
    focus: 'dialog',
  }),
  // A clear asks first. The question takes the focus, and each answer has its own result.
  editable('action.asks', ['action'], 'filtered', [OPEN, button('clearAll')], {
    view: 'question',
    choices: '',
    all: null,
    focus: 'question',
  }),
  editable(
    'action.back',
    ['action'],
    'filtered',
    [OPEN, button('clearAll'), button('confirm.back')],
    { choices: 'Anchor+ Bolt+ Clamp!+ Duct!+ Elbow+ Fuse!+' }
  ),
  editable(
    'action.shows-hidden',
    ['action'],
    'filtered',
    [OPEN, button('clearAll'), button('confirm.show')],
    {
      choices: 'Anchor+ Bolt+ Clamp+ Duct+ Elbow+ Fuse+',
      hidden: '',
      criteria: '',
      revisions: 1,
      same: false,
    }
  ),
  editable(
    'action.clears-only',
    ['action'],
    'filtered',
    [OPEN, button('clearAll'), button('confirm.clear')],
    {
      choices: 'Anchor+ Bolt+ Clamp!+ Duct!+ Elbow+ Fuse!+',
      criteria: '',
      revisions: 1,
      same: false,
    }
  ),
  // The second page starts at its first value, also after the user scrolled the first page.
  editable('action.next-page', ['action'], 'long', [OPEN, { do: 'scrollEnd' }, button('next')], {
    choices: 'Item 51+ Item 52+ Item 53+ Item 54+ Item 55+ Item 56+',
    focus: 'dialog',
  }),
  editable('action.last-page', ['action'], 'long', [OPEN, button('next'), button('next')], {
    choices: 'Item 51+ Item 52+ Item 53+ Item 54+ Item 55+ Item 56+',
    focus: 'dialog',
  }),
  editable('moreFormats.opens', ['moreFormats'], 'stock', [{ do: 'formats' }], {
    dialog: 'numberFormat',
    view: null,
    all: null,
    focus: 'dialog',
  }),
  // The start commits the open edit first. The store refuses this text, so no dialog opens, and
  // the user keeps the text.
  editable(
    'moreFormats.draft',
    ['moreFormats'],
    'stock',
    [{ do: 'type', text: '=SUM(' }, { do: 'formats' }],
    { ...CLOSED, rejections: 1, editing: true }
  ),
];

/**
 * One case for each control of the dialog, and the last item of the number format list: a change
 * to view mode closes the dialog or the list, so no control is left to press.
 */
const IN_VIEW: readonly BrowserCase[] = [
  ...(
    [
      ['choice', choice('Bolt')],
      ['all', { do: 'all' }],
      ['apply', { do: 'apply' }],
      ['close', { do: 'close' }],
      ['action', button('ascending')],
    ] as const
  ).map(([site, step]): BrowserCase => ({
    name: `${site}.view`,
    sites: [site],
    state: 'read-only',
    book: 'plain',
    at: ITEM,
    steps: [OPEN, { do: 'view' }, step],
    want: { ...CLOSED, ...SAVED.plain, pressed: false },
  })),
  {
    name: 'enter.view',
    sites: ['enter'],
    state: 'read-only',
    book: 'stock',
    at: ITEM,
    steps: [OPEN, choice('Bolt'), { do: 'view' }, { do: 'enter' }],
    want: { ...CLOSED, ...SAVED.stock },
  },
  {
    name: 'moreFormats.view',
    sites: ['moreFormats'],
    state: 'read-only',
    book: 'stock',
    at: ITEM,
    steps: [{ do: 'formatsInView' }],
    want: { ...CLOSED, ...SAVED.stock, pressed: false },
  },
];

export const CASES: readonly BrowserCase[] = [...OPENINGS, ...DIALOG, ...IN_VIEW];

/** The faults: each runs a case again and must change each field of `differs`. */
export const FAULTS: readonly {
  readonly fault: Fault;
  readonly name: string;
  readonly differs: readonly (keyof Observation)[];
}[] = [
  { fault: 'absent-consumer', name: 'choice.filters', differs: ['dialog', 'hidden', 'criteria'] },
  { fault: 'wrong-outcome', name: 'choice.filters', differs: ['hidden', 'criteria'] },
  { fault: 'mode-kept', name: 'choice.view', differs: ['pressed', 'dialog'] },
];

/** Every row of a run, in order: the cases, then the faults. */
export const RUNS: readonly { readonly case: BrowserCase; readonly fault: Fault | null }[] = [
  ...CASES.map((k) => ({ case: k, fault: null })),
  ...FAULTS.map((f) => ({ case: CASES.find((k) => k.name === f.name)!, fault: f.fault })),
];
