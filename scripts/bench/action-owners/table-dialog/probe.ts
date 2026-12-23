// The listener probe of the table dialog checks, in its own process because it registers a global
// DOM: `bun probe.ts react|vue`. Each scene mounts the real adapter root over a generated
// workbook, with the toolbar and the grid context menu, and gives one value for each of its checks
// (`probe-cases.ts`). Then each fault runs its scene again.
//
// The readers are counted at run time: the starts and the number format readers through a spy on
// the module that the adapters import, the reads of the list through a spy on the module that
// declares each one, the model and the `on` member of the editor through a wrapper of the one
// instance. A press is a DOM event on the real control.
//
// It prints one JSON line: the values in the order of `ROWS`. It prints no path and no stack. Any
// failure prints the code `probe-failed` only.

import { spyOn } from 'bun:test';
import { join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import * as core from '@xlsx-editor.dev/core/editor';
import type { TableDialog, XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';
import * as lists from '../../../../packages/core/src/editor/filtered-list.ts';
import * as facts from '../../../../packages/core/src/editor/sheet-facts.ts';
import * as sheets from '../../../../packages/core/src/store/workbook/sheet-index.ts';
import * as books from '../../../../packages/core/src/store/workbook/workbook-index.ts';
import { flushEditor, secondaryPress, substituteFonts } from '../clipboard/rig.ts';
import { book } from './book.ts';
import { PROBE_CHECKS, ROWS, type ProbeFault, type Scene } from './probe-cases.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

type Values = Record<string, unknown>;
type Fault = ProbeFault | null;

interface Mounted {
  readonly editor: XlsxEditorInstance;
  menuDisabled(disabled: boolean): void;
  unmount(): void;
}
interface Mounting extends Omit<Mounted, 'editor'> {
  editor(): XlsxEditorInstance | null;
}

const sleep = (ms: number) => new Promise((resolve) => setTimeout(resolve, ms));
const settle = async (editor: XlsxEditorInstance) => {
  await sleep(30);
  flushEditor(editor);
  await sleep(10);
};

/** The context menu starts disabled, so a scene can wrap `editor.on` before the menu listens. */
async function mountReact(bytes: Uint8Array): Promise<Mounting> {
  const { createElement: h } = await import('react');
  const { render } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  let editor: XlsxEditorInstance | null = null;
  const fonts = substituteFonts();
  const onReady = (e: XlsxEditorInstance) => void (editor = e);
  const root = (disabled: boolean) =>
    h(
      XlsxEditor.Root,
      { document: bytes, fonts, mode: 'edit', onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        h(XlsxEditor.Toolbar),
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage),
        h(XlsxEditor.ContextMenu, { disabled })
      )
    );
  const view = render(root(true));
  return {
    editor: () => editor,
    menuDisabled: (disabled) => view.rerender(root(disabled)),
    unmount: () => view.unmount(),
  };
}

async function mountVue(bytes: Uint8Array): Promise<Mounting> {
  const { createApp, h, shallowRef } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  let editor: XlsxEditorInstance | null = null;
  const disabled = shallowRef(true);
  const host = document.createElement('div');
  document.body.append(host);
  const fonts = substituteFonts();
  const onReady = (e: XlsxEditorInstance) => void (editor = e);
  const app = createApp({
    render: () =>
      h(
        vue.XlsxEditorRoot!,
        { document: bytes, fonts, mode: 'edit', onReady },
        {
          default: () =>
            h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
              h(vue.XlsxEditorToolbar!),
              h(vue.XlsxEditorContent!),
              h(vue.StatusMessage!),
              h(vue.XlsxEditorContextMenu!, { disabled: disabled.value }),
            ]),
        }
      ),
  });
  app.mount(host);
  return {
    editor: () => editor,
    menuDisabled: (now) => void (disabled.value = now),
    unmount: () => app.unmount(),
  };
}

const adapter = process.argv[2] === 'vue' ? 'vue' : 'react';

async function mount(scene: Scene): Promise<Mounted> {
  const key = PROBE_CHECKS.find((k) => k.name.startsWith(`${scene}.`))!.book;
  const m = await (adapter === 'react' ? mountReact : mountVue)(book(key));
  for (let i = 0; i < 1000 && m.editor()?.snapshot().status !== 'ready'; i += 1) await sleep(20);
  const editor = m.editor();
  if (!editor) throw new Error('mount');
  for (const scroller of document.querySelectorAll<HTMLElement>('.xlsx-scroller')) {
    Object.defineProperty(scroller, 'clientWidth', { configurable: true, get: () => 800 });
    Object.defineProperty(scroller, 'clientHeight', { configurable: true, get: () => 400 });
  }
  editor.select({ row: 1, col: 0 });
  await settle(editor);
  return { ...m, editor };
}

const one = <T extends HTMLElement>(selector: string): T => {
  const found = document.querySelector<T>(selector);
  if (!found) throw new Error('no control');
  return found;
};
async function click(selector: string, editor: XlsxEditorInstance): Promise<void> {
  one(selector).click();
  await settle(editor);
}
const dialog = () =>
  document.querySelector('.xlsx-dialog')?.getAttribute('data-xlsx-dialog') ?? null;
const pressTable = (e: XlsxEditorInstance) => click('.xlsx-toolbar [data-slot="table.filter"]', e);
async function pressNumber(e: XlsxEditorInstance): Promise<void> {
  await click('.xlsx-toolbar [data-slot="number.format"]', e);
  await click('[data-list-more][data-slot="number.custom"]', e);
}
/** The first button of the dialog's last part: it closes the dialog. */
const close = (e: XlsxEditorInstance) => click('.xlsx-dialog__footer button', e);
/** Another writer changes the first item, and the selection moves inside the table. */
async function change(e: XlsxEditorInstance, text: string, col = 0): Promise<void> {
  if (!e.enterValue(text, { row: 1, col: 0 }).ok) throw new Error('edit');
  e.select({ row: 1, col });
  await settle(e);
}

/** Count each subscription until its unsubscribe runs. */
function counter(fault: Fault) {
  let live = 0;
  return {
    live: () => live,
    wrap(subscribe: () => () => void): () => void {
      live += 1;
      const off = fault === 'deaf' ? () => undefined : subscribe();
      let done = fault === 'leak';
      return () => {
        if (done) return;
        done = true;
        live -= 1;
        off();
      };
    },
  };
}

async function follow(m: Mounted, fault: Fault): Promise<Values> {
  const { editor } = m;
  const count = counter(fault);
  const open = core.openTableDialog;
  const spy = spyOn(core, 'openTableDialog').mockImplementation((e) => {
    const model = open(e) as { subscribe: TableDialog['subscribe'] } & TableDialog;
    if (!model) return model;
    const subscribe = model.subscribe;
    model.subscribe = (listener) => count.wrap(() => subscribe(listener));
    return model;
  });
  const first = () =>
    document.querySelector('.xlsx-dialog__choices .xlsx-dialog__choice-text')?.textContent ?? null;
  const step = async (text: string) => {
    const before = first();
    await change(editor, text);
    return { live: count.live(), before, after: first() };
  };
  try {
    await pressTable(editor);
    const active = await step('Aloe');
    await close(editor);
    const inactive = await step('Aloe');
    await pressTable(editor);
    const reopened = await step('Agave');
    m.unmount();
    await sleep(40);
    const disposed = { live: count.live(), before: first(), after: first() };
    return { active, inactive, reopened, disposed };
  } finally {
    spy.mockRestore();
  }
}

async function question({ editor }: Mounted, fault: Fault): Promise<Values> {
  let moves = 0;
  const { focus } = HTMLElement.prototype;
  HTMLElement.prototype.focus = function (this: HTMLElement, options?: FocusOptions) {
    if (this.classList.contains('xlsx-dialog__question')) {
      if (fault === 'still') return;
      moves += 1;
    }
    focus.call(this, options);
  };
  const inside = () => !!document.activeElement?.classList.contains('xlsx-dialog__question');
  try {
    await pressTable(editor);
    // The dialog of a filtered table ends its filter part with the clear and reapply buttons.
    await click(
      'fieldset:last-of-type .xlsx-dialog__actions:last-child button:nth-child(2)',
      editor
    );
    const active = { moves, inside: inside() };
    const asked = one('.xlsx-dialog__question');
    await close(editor);
    moves = 0;
    if (fault === 'eager') editor.subscribe(() => asked.focus());
    editor.select({ row: 2, col: 0 });
    await settle(editor);
    return { active, disposed: { moves, inside: inside() } };
  } finally {
    HTMLElement.prototype.focus = focus;
  }
}

async function starts({ editor }: Mounted, fault: Fault): Promise<Values> {
  const calls = { number: 0, table: 0 };
  const { numberFormatDialogStart: number, openTableDialog: table } = core;
  const a = spyOn(core, 'numberFormatDialogStart').mockImplementation((e) => {
    calls.number += 1;
    return fault === 'refuse' ? null : number(e);
  });
  const b = spyOn(core, 'openTableDialog').mockImplementation((e) => {
    calls.table += 1;
    return fault === 'refuse' ? null : table(e);
  });
  const reset = () => Object.assign(calls, { number: 0, table: 0 });
  const pressed = async (press: typeof pressTable, draft: boolean) => {
    if (draft && !editor.beginEdit('=SUM(', 'enter').ok) throw new Error('draft');
    reset();
    await press(editor);
    const seen = { ...calls, dialog: dialog() };
    if (seen.dialog) await close(editor);
    if (draft) editor.cancelEdit();
    await settle(editor);
    return seen;
  };
  try {
    const values: Values = {
      number: await pressed(pressNumber, false),
      'number-refused': await pressed(pressNumber, true),
      table: await pressed(pressTable, false),
      'table-refused': await pressed(pressTable, true),
    };
    if (fault === 'eager')
      editor.subscribe(() => {
        calls.number += 1;
        calls.table += 1;
      });
    // Both dialogs are closed again: a change of the workbook and of the selection starts none.
    reset();
    await change(editor, 'Aloe', 1);
    values['number-idle'] = { calls: calls.number, dialog: dialog() };
    values['table-idle'] = { calls: calls.table, dialog: dialog() };
    return values;
  } finally {
    a.mockRestore();
    b.mockRestore();
  }
}

async function reads({ editor }: Mounted, fault: Fault): Promise<Values> {
  const calls = { index: 0, facts: 0, strings: 0, later: 0 };
  let starting = false;
  let listing = false;
  const { openTableDialog: open } = core;
  const { listAt } = lists;
  const { sheetIndex } = sheets;
  const { sheetFacts } = facts;
  const { sharedStringItems } = books;
  // Other code reads the same functions. Only a read in the list of a start counts, or fails.
  const spies = [
    spyOn(core, 'openTableDialog').mockImplementation((e) => {
      starting = true;
      try {
        return open(e);
      } finally {
        starting = false;
      }
    }),
    spyOn(lists, 'listAt').mockImplementation((target) => {
      if (!starting) calls.later += 1;
      listing = starting;
      try {
        return listAt(target);
      } finally {
        listing = false;
      }
    }),
    spyOn(sheets, 'sheetIndex').mockImplementation((part) => {
      if (listing) calls.index += 1;
      return listing && fault === 'no-cells'
        ? sheetIndex({ ...part, root: { ...part.root, children: [] } })
        : sheetIndex(part);
    }),
    spyOn(facts, 'sheetFacts').mockImplementation((sheet) => {
      if (listing) calls.facts += 1;
      return listing && fault === 'no-values' ? facts.NO_FACTS : sheetFacts(sheet);
    }),
    spyOn(books, 'sharedStringItems').mockImplementation((pkg, index) => {
      if (listing) calls.strings += 1;
      return listing && fault === 'no-strings' ? [] : sharedStringItems(pkg, index);
    }),
  ];
  const values: Values = {};
  /** Record the reads since the last step, and the columns and the row numbers that show. */
  const step = (suffix: string) => {
    const { later } = calls;
    const options = document.querySelectorAll('[name="xlsx-table-column"] option');
    const columns = [...options].map((o) => o.textContent);
    const note = document.querySelector('.xlsx-dialog__hint')?.textContent;
    const rows = note?.match(/\d+/g)?.join(' ') ?? null;
    for (const name of ['index', 'facts', 'strings'] as const)
      values[`${name}${suffix}`] = { reads: calls[name], later, columns, rows };
    Object.assign(calls, { index: 0, facts: 0, strings: 0, later: 0 });
  };
  try {
    await pressTable(editor);
    step('');
    await close(editor);
    // This fault starts the dialog again on each change of the editor.
    const off =
      fault === 'eager' ? editor.subscribe(() => void core.openTableDialog(editor)) : null;
    // Another writer renames the first column and clears the row below the list.
    const renamed = editor.enterValue('Part', { row: 0, col: 0 }).ok;
    if (!renamed || !editor.select({ row: 7, col: 2 }) || !editor.clearValues().ok)
      throw new Error('edit');
    editor.select({ row: 1, col: 0 });
    await settle(editor);
    off?.();
    step('-idle');
    await pressTable(editor);
    step('-reopened');
    await close(editor);
    return values;
  } finally {
    for (const spy of spies) spy.mockRestore();
  }
}

async function formats({ editor }: Mounted, fault: Fault): Promise<Values> {
  let reads = 0;
  let steps = 0;
  const { numberFormatDialogCurrent: current, numberFormatDialogApplyStep: step } = core;
  const a = spyOn(core, 'numberFormatDialogCurrent').mockImplementation((e, start) => {
    reads += 1;
    return fault === 'stuck' || current(e, start);
  });
  const b = spyOn(core, 'numberFormatDialogApplyStep').mockImplementation((e, start, code) => {
    steps += 1;
    return fault === 'stuck' ? { kind: 'unchanged' } : step(e, start, code);
  });
  const apply = async (code: string | null) => {
    await pressNumber(editor);
    const { revision } = editor.snapshot();
    steps = 0;
    if (code !== null) {
      const { fireEvent } = await import('@testing-library/react');
      const field = one<HTMLInputElement>('.xlsx-dialog__input');
      if (adapter === 'react') fireEvent.change(field, { target: { value: code } });
      else fireEvent.input(field, { target: { value: code } });
      await settle(editor);
    }
    await click('.xlsx-dialog__footer [data-slot="number.custom"]', editor);
    return { steps, open: dialog() !== null, edits: editor.snapshot().revision - revision };
  };
  const seen = () => ({ read: reads > 0, open: dialog() !== null });
  try {
    await pressNumber(editor);
    reads = 0;
    // A change of another cell keeps the cell of the dialog, and a move of the selection ends it.
    if (!editor.enterValue('8', { row: 6, col: 2 }).ok) throw new Error('edit');
    editor.select({ row: 1, col: 0 });
    await settle(editor);
    const stays = seen();
    if (!stays.open) await pressNumber(editor);
    reads = 0;
    editor.select({ row: 2, col: 0 });
    await settle(editor);
    const moved = seen();
    if (moved.open) await close(editor);
    const unchanged = await apply(null);
    const applies = await apply('0.000');
    if (fault === 'eager')
      editor.subscribe(() => {
        reads += 1;
        steps += 1;
      });
    reads = 0;
    steps = 0;
    const { revision } = editor.snapshot();
    editor.select({ row: 3, col: 0 });
    await settle(editor);
    const open = dialog() !== null;
    return {
      stays,
      moved,
      closed: seen(),
      applies,
      unchanged,
      'no-apply': { steps, open, edits: editor.snapshot().revision - revision },
    };
  } finally {
    a.mockRestore();
    b.mockRestore();
  }
}

async function contextMenu(m: Mounted, fault: Fault): Promise<Values> {
  const { editor } = m;
  const count = counter(fault);
  const target = editor as { on: XlsxEditorInstance['on'] };
  const on = target.on;
  target.on = ((event, handler) =>
    event === 'contextMenu'
      ? count.wrap(() => on(event, handler))
      : on(event, handler)) as XlsxEditorInstance['on'];
  const open = () => document.querySelector('.xlsx-context-menu [role="menu"]') !== null;
  /** A secondary press on a cell of the table: whether the editor took it, and the menu. */
  const press = async () => {
    const taken = secondaryPress(document.body, 1, 0);
    if (taken === null) throw new Error('no cell');
    await settle(editor);
    return { live: count.live(), taken, open: open() };
  };
  const enable = async (enabled: boolean) => {
    m.menuDisabled(!enabled);
    await settle(editor);
    return press();
  };
  try {
    const active = await enable(true);
    const inactive = await enable(false);
    const reopened = await enable(true);
    m.unmount();
    await sleep(40);
    return { active, inactive, reopened, disposed: { live: count.live(), open: open() } };
  } finally {
    target.on = on;
  }
}

const SCENES: Readonly<Record<Scene, (m: Mounted, fault: Fault) => Promise<Values>>> = {
  follow,
  question,
  starts,
  reads,
  formats,
  contextMenu,
};

async function main(): Promise<unknown[]> {
  const runs = new Map<string, Values>();
  const values: unknown[] = [];
  for (const { name, fault } of ROWS) {
    const [scene, value] = name.split('.') as [Scene, string];
    const key = `${scene}/${fault}`;
    let seen = runs.get(key);
    if (!seen) {
      const m = await mount(scene);
      try {
        seen = await SCENES[scene](m, fault);
      } finally {
        if (scene !== 'follow' && scene !== 'contextMenu') m.unmount();
        document.body.replaceChildren();
      }
      runs.set(key, seen);
    }
    values.push(seen[value]);
  }
  return values;
}

if (import.meta.main) {
  main().then(
    (values) => process.stdout.write(`${JSON.stringify(values)}\n`, () => process.exit(0)),
    () => {
      process.stderr.write('probe-failed\n');
      process.exit(1);
    }
  );
}
