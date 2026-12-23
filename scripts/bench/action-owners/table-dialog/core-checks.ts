// The core checks of the table dialog: the start (`openTableDialog`), the table that each action
// reads again (`TableDialogModel.#target`), the subscription of the model, and the filter notice
// of a snapshot (`tableState`). Each check mounts a real editor on a node of a `happy-dom` window
// of this process, over a generated workbook (`book.ts`), and destroys both at the end.
//
// The model subscribes to the editor while it has a listener. The checks count those live
// subscriptions through the `subscribe` member of the one editor instance. A state is the state of
// that subscription: `active`, `inactive` (its last listener left), `reopened` (a new listener),
// and `disposed` (the editor is destroyed).
//
// `FAULTS` runs checks again with a fault: a subscription that stays, a slot that is always on,
// a sheet that never has a hidden row, and a sheet whose rows hold no value. The outcome must then
// differ.

import { spyOn } from 'bun:test';
import { Window } from 'happy-dom';
import {
  createXlsxEditor,
  flushEditor,
} from '../../../../packages/core/src/editor/create-editor.ts';
import { openTableDialog } from '../../../../packages/core/src/editor/table-dialog.ts';
import * as commands from '../../../../packages/core/src/editor/toolbar-commands.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/xlsx-editor.ts';
import * as facts from '../../../../packages/core/src/editor/sheet-facts.ts';
import * as sheets from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import { substituteFonts } from '../clipboard/rig.ts';
import { book, readTable, type BookKey } from './book.ts';

const FILE = 'consumer:packages/core/src/editor/';
export const CORE_SITES = {
  open: `${FILE}table-dialog.ts#openTableDialog:editor.toolbarCommandState:1`,
  target: `${FILE}table-dialog.ts#TableDialogModel.#target:editor.toolbarCommandState:1`,
  follow: `${FILE}table-dialog.ts#TableDialogModel.subscribe:editor.subscribe:1`,
  notice: `${FILE}table-feedback.ts#tableState:store.sheetIndex:1`,
  list: `${FILE}filtered-list.ts#listAt:store.sheetIndex:1`,
  columns: `${FILE}filtered-list.ts#listAt:editor.sheetFacts:1`,
} as const;

type State = 'active' | 'inactive' | 'reopened' | 'disposed';
export type CoreFault = 'leak' | 'always-on' | 'none-hidden' | 'no-values';

/** The editor of one check, and its live subscriptions but the ones that it had at the start. */
interface Rig {
  readonly editor: XlsxEditorInstance;
  readonly live: () => number;
}

export interface CoreCheck {
  readonly name: string;
  readonly site: keyof typeof CORE_SITES;
  readonly state: State;
  readonly book: BookKey;
  readonly run: (rig: Rig) => unknown;
  readonly want: unknown;
}

const IN = { row: 1, col: 0 };
const BELOW = { row: 2, col: 1 };
const OUTSIDE = { row: 0, col: 4 };
const t = (key: string): string => key;
const LOCALE = 'en-US' as never;

/** The first choice of the open list, and why the dialog must close. */
const shown = (model: ReturnType<typeof openTableDialog>) =>
  model && {
    first: model.view(t, LOCALE).choices[0]?.text ?? null,
    closed: model.state().closed,
  };
const saved = (editor: XlsxEditorInstance) => {
  const bytes = editor.save();
  return bytes ? readTable(bytes) : null;
};
/** Another writer changes the first item, so it becomes the first value of the list. */
const outsideEdit = (editor: XlsxEditorInstance) => editor.enterValue('Aloe', IN).ok;

const TABLE_CHECKS: readonly CoreCheck[] = [
  {
    name: 'open.table',
    site: 'open',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => shown(openTableDialog(editor)),
    want: { first: 'Anchor', closed: null },
  },
  {
    name: 'open.outside',
    site: 'open',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => [editor.select(OUTSIDE), shown(openTableDialog(editor))],
    want: [true, null],
  },
  {
    name: 'open.view-mode',
    site: 'open',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => [editor.setMode('view'), shown(openTableDialog(editor))],
    want: [true, null],
  },
  {
    // The start commits the open edit, so the list holds the new text.
    name: 'open.commits-edit',
    site: 'open',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => [
      editor.beginEdit('Aloe', 'enter').ok,
      shown(openTableDialog(editor)),
      editor.snapshot().revision,
    ],
    want: [true, { first: 'Aloe', closed: null }, 1],
  },
  {
    name: 'open.refused-edit',
    site: 'open',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => [
      editor.beginEdit('=SUM(', 'enter').ok,
      shown(openTableDialog(editor)),
      editor.snapshot().revision,
    ],
    want: [true, null, 0],
  },
  {
    name: 'target.inside-stays',
    site: 'target',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => follow(editor, () => editor.select(BELOW)),
    want: [true, { first: 'Anchor', closed: null }],
  },
  {
    name: 'target.outside-closes',
    site: 'target',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => follow(editor, () => editor.select(OUTSIDE)),
    want: [true, { first: 'Anchor', closed: 'lost' }],
  },
  {
    name: 'target.view-closes',
    site: 'target',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => follow(editor, () => editor.setMode('view')),
    want: [true, { first: 'Anchor', closed: 'lost' }],
  },
  {
    // With no listener, the action itself reads the table again. It writes nothing outside it.
    name: 'target.lost-action',
    site: 'target',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => {
      const model = openTableDialog(editor)!;
      model.check('Bolt', false);
      editor.select(OUTSIDE);
      model.apply();
      return [model.state().closed, editor.snapshot().revision, saved(editor)?.criteria];
    },
    want: ['lost', 0, ''],
  },
  {
    name: 'target.action',
    site: 'target',
    state: 'active',
    book: 'stock',
    run: ({ editor }) => {
      const model = openTableDialog(editor)!;
      model.check('Bolt', false);
      model.apply();
      return [model.state().closed, editor.snapshot().revision, saved(editor)?.hidden];
    },
    want: ['applied', 1, '2 5'],
  },
  {
    name: 'follow.active',
    site: 'follow',
    state: 'active',
    book: 'stock',
    run: ({ editor, live }) => {
      const model = openTableDialog(editor)!;
      const before = live();
      let calls = 0;
      // Two listeners of the dialog share one subscription of the editor.
      model.subscribe(() => (calls += 1));
      model.subscribe(() => undefined);
      return [before, live(), outsideEdit(editor), shown(model), calls];
    },
    want: [0, 1, true, { first: 'Aloe', closed: null }, 1],
  },
  {
    name: 'follow.inactive',
    site: 'follow',
    state: 'inactive',
    book: 'stock',
    run: ({ editor, live }) => {
      const model = openTableDialog(editor)!;
      let calls = 0;
      model.subscribe(() => (calls += 1))();
      return [live(), outsideEdit(editor), shown(model), calls];
    },
    want: [0, true, { first: 'Anchor', closed: null }, 0],
  },
  {
    // The new listener gives the dialog the change that it missed.
    name: 'follow.reopened',
    site: 'follow',
    state: 'reopened',
    book: 'stock',
    run: ({ editor, live }) => {
      const model = openTableDialog(editor)!;
      model.subscribe(() => undefined)();
      const missed = [outsideEdit(editor), shown(model)];
      model.subscribe(() => undefined);
      return [...missed, live(), shown(model)];
    },
    want: [true, { first: 'Anchor', closed: null }, 1, { first: 'Aloe', closed: null }],
  },
  {
    // The destroy tells no listener. A later action finds no table and writes nothing, and the
    // stop of the adapter leaves no subscription.
    name: 'follow.disposed',
    site: 'follow',
    state: 'disposed',
    book: 'stock',
    run: ({ editor, live }) => {
      const model = openTableDialog(editor)!;
      let calls = 0;
      const off = model.subscribe(() => (calls += 1));
      editor.destroy();
      const told = calls;
      model.sort(false);
      off();
      return [told, model.state().closed, live()];
    },
    want: [0, 'lost', 0],
  },
  {
    name: 'notice.none',
    site: 'notice',
    state: 'active',
    book: 'plain',
    run: ({ editor }) => editor.snapshot().filterNotice,
    want: null,
  },
  {
    name: 'notice.criteria',
    site: 'notice',
    state: 'active',
    book: 'filtered',
    run: ({ editor }) => editor.snapshot().filterNotice,
    want: {
      table: 'Stock',
      tables: 1,
      worksheet: false,
      hiddenTable: '',
      hiddenTables: 0,
      hiddenWorksheet: false,
    },
  },
  {
    // A clear keeps the records hidden that were hidden at open: the notice names the table.
    name: 'notice.hidden',
    site: 'notice',
    state: 'active',
    book: 'filtered',
    run: ({ editor }) => {
      const model = openTableDialog(editor)!;
      model.clear(true);
      model.answer('clear');
      return editor.snapshot().filterNotice;
    },
    want: {
      table: '',
      tables: 0,
      worksheet: false,
      hiddenTable: 'Stock',
      hiddenTables: 1,
      hiddenWorksheet: false,
    },
  },
  {
    name: 'notice.shown-again',
    site: 'notice',
    state: 'active',
    book: 'filtered',
    run: ({ editor }) => {
      const model = openTableDialog(editor)!;
      model.askToShow();
      model.answer('show');
      return editor.snapshot().filterNotice;
    },
    want: null,
  },
];

/** The checks of a list with a worksheet filter: they read the header cells and the row below. */
const LIST_CHECKS: readonly CoreCheck[] = [
  {
    name: 'list.names',
    site: 'list',
    state: 'active',
    book: 'list',
    run: ({ editor }) =>
      openTableDialog(editor)
        ?.view(t, LOCALE)
        .columns.map((x) => x.label),
    want: ['Item', 'Zone', 'Count'],
  },
  {
    // The header cells are the names, and no other part holds them.
    name: 'list.renamed',
    site: 'list',
    state: 'active',
    book: 'list',
    run: ({ editor }) => [
      editor.enterValue('Part', { row: 0, col: 0 }).ok,
      openTableDialog(editor)?.view(t, LOCALE).columns[0]?.label,
    ],
    want: [true, 'Part'],
  },
  {
    name: 'list.below',
    site: 'columns',
    state: 'active',
    book: 'list',
    run: ({ editor }) => openTableDialog(editor)?.view(t, LOCALE).rangeNote,
    want: 'dialogs.table.list.range dialogs.table.list.below',
  },
  {
    name: 'list.nothing-below',
    site: 'columns',
    state: 'active',
    book: 'list',
    run: ({ editor }) => {
      editor.select({ row: 7, col: 2 });
      const cleared = editor.clearValues().ok;
      editor.select(IN);
      return [cleared, openTableDialog(editor)?.view(t, LOCALE).rangeNote];
    },
    want: [true, 'dialogs.table.list.range'],
  },
  {
    // The record of `Duct` is hidden: the sort asks, writes nothing, and then moves it.
    name: 'list.sort-asks',
    site: 'columns',
    state: 'active',
    book: 'list',
    run: ({ editor }) => {
      const model = openTableDialog(editor)!;
      model.setColumn(2);
      model.sort(false);
      const asked = [model.state().focus, editor.snapshot().revision];
      model.answer('sort');
      const after = saved(editor);
      return [asked, model.state().closed, after?.records, after?.hidden];
    },
    want: [
      ['confirm', 0],
      'applied',
      'Fuse=1 Anchor=2 Bolt=4 Elbow=5 Duct=7 Clamp=9 undefined=28',
      '6',
    ],
  },
];

export const CORE_CHECKS: readonly CoreCheck[] = [...TABLE_CHECKS, ...LIST_CHECKS];

/** The checks that each fault must change. */
export const FAULTS: readonly { readonly fault: CoreFault; readonly names: readonly string[] }[] = [
  { fault: 'leak', names: ['follow.inactive', 'follow.disposed'] },
  { fault: 'always-on', names: ['open.view-mode', 'target.view-closes'] },
  { fault: 'none-hidden', names: ['notice.hidden'] },
  { fault: 'no-values', names: ['list.below'] },
];

/** Open the dialog, follow the editor, and do `act`. */
function follow(editor: XlsxEditorInstance, act: () => boolean) {
  const model = openTableDialog(editor)!;
  model.subscribe(() => undefined);
  return [act(), shown(model)];
}

/** Run one check in an editor of its own. */
export async function runCheck(check: CoreCheck, fault?: CoreFault): Promise<unknown> {
  const win = new Window();
  const editor = createXlsxEditor({ fonts: substituteFonts() });
  const restore: (() => void)[] = [];
  try {
    const host = win.document.createElement('div');
    win.document.body.appendChild(host);
    editor.attach(host as unknown as HTMLElement);
    if ((await editor.load(book(check.book))).status !== 'ready') return 'not-ready';
    flushEditor(editor);
    editor.select(IN);
    let live = 0;
    const target = editor as { subscribe: XlsxEditorInstance['subscribe'] };
    const subscribe = target.subscribe;
    target.subscribe = (listener) => {
      const off = subscribe(listener);
      live += 1;
      let done = fault === 'leak';
      return () => {
        if (done) return;
        done = true;
        live -= 1;
        off();
      };
    };
    if (fault === 'always-on') {
      const on = commands.toolbarCommandState(editor.snapshot(), 'table.filter');
      const spy = spyOn(commands, 'toolbarCommandState').mockImplementation(() => on);
      restore.push(() => spy.mockRestore());
    }
    if (fault === 'none-hidden') {
      const spy = spyOn(sheets, 'hiddenRowsBetween').mockImplementation(() => 0);
      restore.push(() => spy.mockRestore());
    }
    if (fault === 'no-values') {
      const none = { size: 0, has: () => false, next: () => undefined, prev: () => undefined };
      const spy = spyOn(facts, 'sheetFacts').mockImplementation(() => ({
        lastRow: -1,
        lastCol: -1,
        column: () => none,
        row: () => none,
      }));
      restore.push(() => spy.mockRestore());
    }
    return check.run({ editor, live: () => live });
  } catch {
    return 'threw';
  } finally {
    for (const undo of restore) undo();
    editor.destroy();
    await win.happyDOM.close();
  }
}
