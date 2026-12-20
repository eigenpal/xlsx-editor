// The adapter part of the `files` checks, run in its own process (`adapter-checks.ts`) because it
// registers a global DOM: `bun adapter-probe.ts react|vue`. It mounts the real adapter root
// over a generated workbook, starts a file session over the editor that the root made, closes
// the session, and checks cleanup in each adapter. It prints one JSON line: the observations of
// each check, and those of the same run with the harness faults of `ADAPTER_FAULTS`. It prints
// no workbook text and no path. Any failure prints the code `probe-failed` only.

import { join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { Component } from 'vue';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import {
  ADAPTER_FAULTS,
  LAST_EDIT,
  LOCALE,
  type AdapterFaults,
  type FileAdapter,
} from './adapter-checks.ts';
import { savedA1 } from './event-cases.ts';
import { plainBook } from './fixtures.ts';
import { installOnSpy, installStoreSpy } from './spies.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

type Observed = Record<string, unknown>;

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));

/** Wait until `ready()` holds, at most `ms`. */
async function until(ready: () => boolean, ms = 30_000): Promise<boolean> {
  for (let waited = 0; waited < ms; waited += 20) {
    if (ready()) return true;
    await sleep(20);
  }
  return ready();
}

async function sessionClose(
  adapter: string,
  editor: XlsxEditorInstance,
  spy: ReturnType<typeof installStoreSpy>,
  faults: AdapterFaults,
  out: Observed
) {
  const { createWorkbookFileSession } =
    await import('../../../../packages/core/src/editor/file-session.ts');
  const { editingOf } = await import('../../../../packages/core/src/editor/cell-editing.ts');
  const { flushEditor } = await import('../../../../packages/core/src/editor/create-editor.ts');
  const on = installOnSpy(editor, faults.leakEditorListener);
  try {
    const session = createWorkbookFileSession(editor);
    let notes = 0;
    session.subscribe(() => (notes += 1));
    const opened = await session.open(plainBook(2));
    flushEditor(editor);
    const store = editingOf(editor)?.target?.store ?? null;
    const before = { live: on.live, store: spy.live(store) };
    let n = notes;
    session.close();
    const closeNotes = notes - n;
    const refused = await session.save();
    out[`files.${adapter}.session-close.active`] = {
      opened: opened.ok,
      before,
      live: on.live,
      store: spy.live(store),
      notes: closeNotes,
      save: session.state().save,
      code: refused.ok ? 'saved' : refused.code,
    };
    n = notes;
    session.close();
    const again = await session.open(plainBook(1));
    out[`files.${adapter}.session-close.disposed`] = {
      notes: notes - n,
      code: again.ok ? 'opened' : again.code,
      live: on.live,
      store: spy.live(store),
    };
    return store;
  } finally {
    on.restore();
  }
}

type Run = 'session' | 'active' | 'disposed';

/** A separate mount for each cleanup path keeps the session check free of draft edits. */
async function lastEdit(
  adapter: FileAdapter,
  state: Exclude<Run, 'session'>,
  faults: AdapterFaults,
  e: XlsxEditorInstance,
  spy: ReturnType<typeof installStoreSpy>,
  host: HTMLElement,
  changes: () => number,
  unmount: () => void
): Promise<Observed> {
  const { substituteFonts } = await import('./core-cases.ts');
  const { editingOf } = await import('../../../../packages/core/src/editor/cell-editing.ts');
  const store = editingOf(e)?.target?.store;
  const target = await sessionClose(adapter, e, spy, {}, {});
  const opened = e.snapshot();
  const live = spy.live(target);
  // A nonempty save from before the edit must fail the content check on its own.
  const stale = state === 'active' && faults.saveBeforeEdit ? e.save() : null;
  const saves: (Uint8Array | null)[] = [];
  let edits = 0;
  let notices = 0;
  e.on('change', (c) => {
    notices++;
    if (c.source) return;
    const s = e.snapshot();
    if (
      s.status === 'ready' &&
      !s.editing &&
      c.revision === opened.revision + 1 &&
      s.revision === c.revision &&
      s.activeCell?.content === LAST_EDIT
    )
      edits++;
    saves.push(stale ?? e.save());
  });
  const draft = e.setEditText(LAST_EDIT).ok;
  if (state === 'active') e.destroy();
  else if (!faults.skipUnmount) unmount();
  const before = changes();
  const kept = e.snapshot();
  const after = await e.load(plainBook(1));
  return {
    [`files.${adapter}.last-edit.${state}`]: {
      draft,
      replaced: !!store && !!target && store !== target,
      live,
      status: after.status,
      sheets: after.sheets.length,
      same: after === kept && after === e.snapshot(),
      notified: changes() > before,
      store: spy.live(store) + spy.live(target),
      host: host.childElementCount,
      heardEdit: notices === 1 && edits === 1,
      savedEdit: await savedA1(substituteFonts(), saves, LAST_EDIT),
    },
  };
}

async function reactRun(faults: AdapterFaults, state: Run): Promise<Observed> {
  const out: Observed = {};
  const { createElement } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page: React then expects no `act`.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const { editorTextOf } = await import('../../../../packages/core/src/editor/editor-text.ts');
  const { substituteFonts } = await import('./core-cases.ts');
  const spy = installStoreSpy();
  try {
    let editor: XlsxEditorInstance | null = null;
    let changes = 0;
    const view = render(
      createElement(
        'div',
        { style: { height: 400 } },
        createElement(XlsxEditor, {
          document: plainBook(1),
          fonts: substituteFonts(),
          locale: LOCALE,
          onReady: (e: XlsxEditorInstance) => (editor = e),
          onChange: () => (changes += 1),
        })
      )
    );
    if (!(await until(() => editor !== null))) return out;
    const e = editor as unknown as XlsxEditorInstance;
    if (state !== 'session')
      return await lastEdit(
        'react',
        state,
        faults,
        e,
        spy,
        view.container,
        () => changes,
        () => view.unmount()
      );
    const c0 = changes;
    const edited = e.enterValue('4').ok;
    out['files.react.root.active'] = {
      status: e.snapshot().status,
      text: editorTextOf(e)('sheetTabs.newSheetName', { n: 3 }),
      edited,
      notified: changes > c0,
      grid: view.container.querySelector('canvas') !== null,
    };
    const store = await sessionClose('react', e, spy, faults, out);
    const c1 = changes;
    if (!faults.skipUnmount) view.unmount();
    const after = await e.load(plainBook(1));
    out['files.react.root.disposed'] = {
      status: after.status,
      notified: changes > c1,
      store: spy.live(store),
      host: view.container.childElementCount,
    };
  } finally {
    cleanup();
    spy.restore();
  }
  return out;
}

async function vueRun(faults: AdapterFaults, state: Run): Promise<Observed> {
  const out: Observed = {};
  const { createApp, h } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package, which the
  // scripts' type check does not apply.
  const vueEntry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const { XlsxEditor } = (await import(vueEntry)) as { XlsxEditor: Component };
  const { substituteFonts } = await import('./core-cases.ts');
  const spy = installStoreSpy();
  const host = document.createElement('div');
  document.body.append(host);
  let editor: XlsxEditorInstance | null = null;
  let changes = 0;
  let mounted = false;
  const app = createApp({
    render: () =>
      h('div', { style: { height: '400px' } }, [
        h(XlsxEditor, {
          document: plainBook(1),
          fonts: substituteFonts(),
          locale: LOCALE,
          onReady: (e: XlsxEditorInstance) => (editor = e),
          onChange: () => (changes += 1),
        }),
      ]),
  });
  try {
    app.mount(host);
    mounted = true;
    if (!(await until(() => editor !== null))) return out;
    const e = editor as unknown as XlsxEditorInstance;
    if (state !== 'session')
      return await lastEdit(
        'vue',
        state,
        faults,
        e,
        spy,
        host,
        () => changes,
        () => {
          app.unmount();
          mounted = false;
        }
      );
    await sessionClose('vue', e, spy, faults, out);
  } finally {
    if (mounted) app.unmount();
    host.remove();
    spy.restore();
  }
  return out;
}

async function main(adapter: string | undefined) {
  if (adapter !== 'react' && adapter !== 'vue') throw new Error('unknown adapter');
  const mount = adapter === 'react' ? reactRun : vueRun;
  const run = async (faults: AdapterFaults) => ({
    ...(await mount(faults, 'session')),
    ...(await mount(faults, 'active')),
    ...(await mount(faults, 'disposed')),
  });
  const observed = await run({});
  const control = await run(ADAPTER_FAULTS);
  return { schema: 1, adapter, observed, control };
}

if (import.meta.main) {
  let line: string;
  try {
    line = JSON.stringify(await main(process.argv[2]));
  } catch {
    line = JSON.stringify({ schema: 1, error: 'probe-failed' });
  }
  // The process ends here: React and Vue may still hold scheduled work for the global DOM.
  await new Promise((done) => process.stdout.write(line + '\n', () => done(null)));
  process.exit(0);
}
