// The checks of the adapter reads of the table dialog: what each listener and each reader of the
// dialog parts does while the part is open, closed, open again, and gone. `probe.ts` runs them in
// a child process for each adapter, over the real adapter root. This file holds what each check
// must give, so the parent process compares, and the child only observes.
//
// `FAULTS` lists what each harness fault must change. A fault changes the reader at run time,
// never the source: an unsubscribe that does nothing (`leak`), a subscription that hears nothing
// (`deaf`), a start that always refuses (`refuse`), a reader that also runs on each editor change
// (`eager`), a check that never ends the dialog (`stuck`), and a focus that never moves (`still`).
// `no-cells`, `no-values` and `no-strings` give the start of the dialog an index with no cell, the
// facts of a sheet with no value, and a shared string table with no item.

import type { SubjectState } from '../../action-inventory/index.ts';
import type { BookKey } from './book.ts';
import type { PageAdapter } from './browser-cases.ts';

export type ProbeFault =
  | 'leak'
  | 'deaf'
  | 'refuse'
  | 'eager'
  | 'stuck'
  | 'still'
  | 'no-cells'
  | 'no-values'
  | 'no-strings';

/** The names of the scenes of `probe.ts`. Each mounts one root and gives one value for a check. */
export type Scene = 'follow' | 'question' | 'starts' | 'reads' | 'formats' | 'contextMenu';

export interface ProbeCheck {
  /** `<scene>.<value>`: the scene, and its value of this check. */
  readonly name: `${Scene}.${string}`;
  readonly state: SubjectState;
  readonly book: BookKey;
  readonly want: unknown;
  /** The subjects of the check in one adapter. */
  readonly sites: (adapter: PageAdapter) => readonly string[];
}

const src = (a: PageAdapter, file: string) => `packages/${a}/src/${file}`;
const tableDialog = (a: PageAdapter) => [
  `consumer:${src(a, 'toolbar/TableDialog.tsx')}#TableDialog:editor.subscribe:1`,
];
/** The stop of the model in Vue. In React, `useSyncExternalStore` owns it. */
const withStop = (a: PageAdapter) => [
  ...tableDialog(a),
  ...(a === 'vue' ? ['lifecycle:vue/TableDialog:onBeforeUnmount@scope>off()'] : []),
];
/** The focus effect in React. In Vue, a watcher moves the focus, and it is no lifecycle route. */
const focusEffect = (a: PageAdapter) =>
  a === 'react'
    ? ['lifecycle:react/TableDialog:useEffect@cleanup>returns:question.current.focus']
    : [];
/** The start of each dialog: the number format dialog holds its own, and the registry the other. */
const START = {
  number: 'toolbar/NumberFormatDialog.tsx#NumberFormatDialogHost',
  table: 'toolbar/dialog-host.tsx#DIALOGS',
} as const;
const starts = (which: keyof typeof START, dispatch: boolean) => (a: PageAdapter) => [
  `consumer:${src(a, START[which])}:editor.toolbarCommandState:1`,
  ...(dispatch
    ? [`dynamic:${src(a, 'toolbar/dialog-host.tsx')}#DialogHost:computed-member-call:1`]
    : []),
];
/** The reads that the start of the table dialog reaches through `openTableDialog` and `listAt`. */
const reads =
  (reader: 'store.sheetIndex' | 'editor.sheetFacts' | 'store.sharedStringItems') =>
  (a: PageAdapter) => [`consumer:${src(a, 'toolbar/dialog-host.tsx')}#DIALOGS:${reader}:1`];
const formats = (which: 1 | 2) => (a: PageAdapter) => [
  `consumer:${src(a, 'toolbar/NumberFormatDialog.tsx')}#NumberFormatDialog:editor.toolbarCommandState:${which}`,
];
const contextMenu = (a: PageAdapter) => [
  `consumer:${src(a, 'menu/ContextMenu.tsx')}#XlsxEditorContextMenuRoot:editor.on:1`,
];

const check = (
  name: ProbeCheck['name'],
  state: SubjectState,
  book: BookKey,
  sites: ProbeCheck['sites'],
  want: unknown
): ProbeCheck => ({ name, state, book, sites, want });

export const PROBE_CHECKS: readonly ProbeCheck[] = [
  // One listener while the dialog is open: a change of the workbook by others shows in the list.
  check('follow.active', 'active', 'stock', withStop, { live: 1, before: 'Anchor', after: 'Aloe' }),
  check('follow.inactive', 'inactive', 'stock', tableDialog, {
    live: 0,
    before: null,
    after: null,
  }),
  check('follow.reopened', 'reopened', 'stock', tableDialog, {
    live: 1,
    before: 'Aloe',
    after: 'Agave',
  }),
  // The root unmounts with the dialog open.
  check('follow.disposed', 'disposed', 'stock', withStop, { live: 0, before: null, after: null }),
  // The question takes the focus one time, and nothing moves it after the dialog closes.
  check('question.active', 'active', 'filtered', focusEffect, { moves: 1, inside: true }),
  check('question.disposed', 'disposed', 'filtered', focusEffect, { moves: 0, inside: false }),
  // One press runs the start of its own slot one time. A refused start opens no dialog.
  check('starts.number', 'active', 'stock', starts('number', true), {
    number: 1,
    table: 0,
    dialog: 'numberFormat',
  }),
  check('starts.number-refused', 'active', 'stock', starts('number', true), {
    number: 1,
    table: 0,
    dialog: null,
  }),
  check('starts.number-idle', 'inactive', 'stock', starts('number', false), {
    calls: 0,
    dialog: null,
  }),
  check('starts.table', 'active', 'stock', starts('table', true), {
    number: 0,
    table: 1,
    dialog: 'table',
  }),
  check('starts.table-refused', 'active', 'stock', starts('table', true), {
    number: 0,
    table: 1,
    dialog: null,
  }),
  check('starts.table-idle', 'inactive', 'stock', starts('table', false), {
    calls: 0,
    dialog: null,
  }),
  // A start on a worksheet list reads the index and the facts of the sheet one time, and the shared
  // string of each column name. No list is read outside a start (`later`), and none while the
  // dialog is closed. The next start reads the renamed column and the cleared row below the list.
  // A read has no `reopened` state in the inventory, so that check is an `active` one.
  ...(
    [
      ['index', reads('store.sheetIndex'), 1],
      ['facts', reads('editor.sheetFacts'), 1],
      ['strings', reads('store.sharedStringItems'), 3],
    ] as const
  ).flatMap(([name, sites, count]) => [
    check(`reads.${name}`, 'active', 'strings', sites, {
      reads: count,
      later: 0,
      columns: ['Item', 'Zone', 'Count'],
      rows: '2 7 1 8',
    }),
    check(`reads.${name}-idle`, 'inactive', 'strings', sites, {
      reads: 0,
      later: 0,
      columns: [],
      rows: null,
    }),
    check(`reads.${name}-reopened`, 'active', 'strings', sites, {
      reads: count,
      later: 0,
      columns: ['Part', 'Zone', 'Count'],
      rows: '2 7 1',
    }),
  ]),
  // The number format dialog stays for its own cell only, and one Apply is one step.
  check('formats.stays', 'active', 'stock', formats(1), { read: true, open: true }),
  check('formats.moved', 'active', 'stock', formats(1), { read: true, open: false }),
  check('formats.closed', 'inactive', 'stock', formats(1), { read: false, open: false }),
  check('formats.applies', 'active', 'stock', formats(2), { steps: 1, open: false, edits: 1 }),
  check('formats.unchanged', 'active', 'stock', formats(2), { steps: 1, open: false, edits: 0 }),
  check('formats.no-apply', 'inactive', 'stock', formats(2), { steps: 0, open: false, edits: 0 }),
  // One listener for the menu request. While the menu is off, the browser keeps the press.
  check('contextMenu.active', 'active', 'stock', contextMenu, { live: 1, taken: true, open: true }),
  check('contextMenu.inactive', 'inactive', 'stock', contextMenu, {
    live: 0,
    taken: false,
    open: false,
  }),
  check('contextMenu.reopened', 'reopened', 'stock', contextMenu, {
    live: 1,
    taken: true,
    open: true,
  }),
  check('contextMenu.disposed', 'disposed', 'stock', contextMenu, { live: 0, open: false }),
];

/** The checks that each fault must change, in both adapters. */
export const FAULTS: readonly {
  readonly fault: ProbeFault;
  readonly scene: Scene;
  readonly names: readonly ProbeCheck['name'][];
}[] = [
  { fault: 'leak', scene: 'follow', names: ['follow.inactive', 'follow.disposed'] },
  { fault: 'deaf', scene: 'follow', names: ['follow.active', 'follow.reopened'] },
  { fault: 'still', scene: 'question', names: ['question.active'] },
  { fault: 'eager', scene: 'question', names: ['question.disposed'] },
  { fault: 'refuse', scene: 'starts', names: ['starts.number', 'starts.table'] },
  { fault: 'eager', scene: 'starts', names: ['starts.number-idle', 'starts.table-idle'] },
  { fault: 'no-cells', scene: 'reads', names: ['reads.index', 'reads.index-reopened'] },
  { fault: 'no-values', scene: 'reads', names: ['reads.facts', 'reads.facts-reopened'] },
  { fault: 'no-strings', scene: 'reads', names: ['reads.strings', 'reads.strings-reopened'] },
  {
    fault: 'eager',
    scene: 'reads',
    names: ['reads.index-idle', 'reads.facts-idle', 'reads.strings-idle'],
  },
  { fault: 'stuck', scene: 'formats', names: ['formats.moved', 'formats.applies'] },
  { fault: 'eager', scene: 'formats', names: ['formats.closed', 'formats.no-apply'] },
  { fault: 'leak', scene: 'contextMenu', names: ['contextMenu.inactive', 'contextMenu.disposed'] },
  { fault: 'deaf', scene: 'contextMenu', names: ['contextMenu.active', 'contextMenu.reopened'] },
];

/** The values that a child prints: one for each check, then one for each check of each fault. */
export const ROWS: readonly {
  readonly name: ProbeCheck['name'];
  readonly fault: ProbeFault | null;
}[] = [
  ...PROBE_CHECKS.map((k) => ({ name: k.name, fault: null })),
  ...FAULTS.flatMap((f) => f.names.map((name) => ({ name, fault: f.fault }))),
];
