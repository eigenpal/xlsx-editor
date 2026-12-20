// The save key probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each bar (toolbar, menu bar) it mounts the real adapter root
// with that bar alone over a generated workbook, and presses Control and S on the grid and on a
// field of the host page. Then it removes the bar's `onSave`, and later unmounts the bar, while
// the editor stays open, and presses the key again each time. A spy on the document counts the
// live `keydown` listeners of the capture phase, where `listenSaveKey` listens. The same run
// repeats with the harness fault of a spy that never removes such a listener.
//
// It prints one JSON line of observations. It prints no workbook text and no path. Any failure
// prints the code `probe-failed` only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import { BARS, saveKeyBook, type ProbeFaults } from './cases.ts';
import type { Bar, Host } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

type Observed = Record<string, unknown>;

const fontsDir = join(
  dirname(
    Bun.resolveSync(
      '@docx-editor.dev/fonts/package.json',
      join(import.meta.dir, '../../../../packages/core/src')
    )
  ),
  'assets'
);
const FONTS: FontSource[] = [
  {
    family: 'Carlito',
    bold: false,
    italic: false,
    bytes: new Uint8Array(readFileSync(join(fontsDir, 'Carlito-Regular.ttf'))),
    origin: 'substitute',
  },
];

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function until(ready: () => boolean, ms = 20_000): Promise<boolean> {
  for (let waited = 0; waited < ms; waited += 20) {
    if (ready()) return true;
    await sleep(20);
  }
  return ready();
}

const isCapture = (o: unknown) =>
  o === true ||
  (typeof o === 'object' && o !== null && (o as AddEventListenerOptions).capture === true);

/**
 * Count the live capture-phase `keydown` listeners of the document. With `leak`, a removal of
 * such a listener does nothing: the harness fault of a listener that stays attached.
 */
function keySpy(leak: boolean) {
  const doc = document;
  const add = doc.addEventListener.bind(doc);
  const remove = doc.removeEventListener.bind(doc);
  const live = new Set<unknown>();
  type Listen = (type: string, l: EventListener, o?: boolean | AddEventListenerOptions) => void;
  const own = doc as unknown as { addEventListener: Listen; removeEventListener: Listen };
  own.addEventListener = (type, l, o) => {
    if (type === 'keydown' && isCapture(o) && l) live.add(l);
    add(type, l, o);
  };
  own.removeEventListener = (type, l, o) => {
    if (type === 'keydown' && isCapture(o) && l) {
      if (leak) return;
      live.delete(l);
    }
    remove(type, l, o);
  };
  return {
    get live() {
      return live.size;
    },
    restore() {
      Reflect.deleteProperty(doc, 'addEventListener');
      Reflect.deleteProperty(doc, 'removeEventListener');
    },
  };
}

/** Press Control and S on `target`. Returns whether a listener took the key. */
function pressSave(target: Element): boolean {
  const event = new KeyboardEvent('keydown', {
    key: 's',
    ctrlKey: true,
    bubbles: true,
    cancelable: true,
  });
  target.dispatchEvent(event);
  return event.defaultPrevented;
}

/** One mounted root with one bar: `set` shows or hides the bar, and gives it `onSave` or not. */
interface Mounted {
  readonly container: HTMLElement;
  editor(): XlsxEditorInstance | null;
  set(show: boolean, saves: boolean): Promise<void>;
  unmount(): void;
}

interface Saves {
  starts: number;
  delivered: number;
  zip: boolean;
  readonly onSave: (bytes: Uint8Array) => void;
  readonly onSaveStart: () => void;
}

function saveCounter(): Saves {
  const s: Saves = {
    starts: 0,
    delivered: 0,
    zip: false,
    onSave: (bytes) => {
      s.delivered += 1;
      s.zip = bytes[0] === 0x50 && bytes[1] === 0x4b;
    },
    onSaveStart: () => {
      s.starts += 1;
    },
  };
  return s;
}

async function mountReact(bar: Bar, saves: Saves): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const Bar = bar === 'toolbar' ? XlsxEditor.Toolbar : XlsxEditor.Menu;
  const book = saveKeyBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const props = { onSave: saves.onSave, onSaveStart: saves.onSaveStart };
  const tree = (show: boolean, withSave: boolean) =>
    h(
      XlsxEditor.Root,
      { document: book, fonts: FONTS, onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        show ? h(Bar, withSave ? props : {}) : null,
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage)
      )
    );
  const view = render(tree(true, true));
  return {
    container: view.container,
    editor: () => editor,
    async set(show, withSave) {
      view.rerender(tree(show, withSave));
      await sleep(30);
    },
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue(bar: Bar, saves: Saves): Promise<Mounted> {
  const { createApp, h, nextTick, reactive } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  const Bar = bar === 'toolbar' ? vue.XlsxEditorToolbar! : vue.XlsxEditorMenu!;
  const book = saveKeyBook();
  let editor: XlsxEditorInstance | null = null;
  const state = reactive({ show: true, saves: true });
  const props = { onSave: saves.onSave, onSaveStart: saves.onSaveStart };
  const host = document.createElement('div');
  document.body.append(host);
  const app = createApp({
    render: () =>
      h(
        vue.XlsxEditorRoot!,
        { document: book, fonts: FONTS, onReady: (e: XlsxEditorInstance) => (editor = e) },
        {
          default: () =>
            h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
              state.show ? h(Bar, state.saves ? props : {}) : null,
              h(vue.XlsxEditorContent!),
              h(vue.StatusMessage!),
            ]),
        }
      ),
  });
  app.mount(host);
  return {
    container: host,
    editor: () => editor,
    async set(show, withSave) {
      state.show = show;
      state.saves = withSave;
      await nextTick();
      await sleep(30);
    },
    unmount() {
      app.unmount();
      host.remove();
    },
  };
}

/** The observations of one bar in one host, with `faults`. */
async function barRun(host: Host, bar: Bar, faults: ProbeFaults): Promise<Observed> {
  const out: Observed = {};
  const id = `save-keys.${host}.${bar}`;
  const saves = saveCounter();
  const spy = keySpy(!!faults.leakKeyListener);
  const field = document.createElement('input');
  document.body.append(field);
  let mounted: Mounted | null = null;
  try {
    mounted = await (host === 'react' ? mountReact : mountVue)(bar, saves);
    const m = mounted;
    if (!(await until(() => m.editor()?.snapshot().status === 'ready'))) return out;
    await sleep(30);
    const grid = m.container.querySelector('.xlsx-scroller');
    if (!grid) return out;
    const status = () => m.editor()?.snapshot().status ?? null;
    const shown = spy.live;

    // Active: the key on the grid saves once; the key in a field of the host page does not.
    let taken = pressSave(grid);
    const delivered = await until(() => saves.delivered === 1, 10_000);
    out[`${id}.active.inside`] = {
      taken,
      starts: saves.starts,
      delivered: delivered ? saves.delivered : 0,
      zip: saves.zip,
    };
    taken = pressSave(field);
    await sleep(30);
    out[`${id}.active.outside`] = { taken, starts: saves.starts, delivered: saves.delivered };

    // Disposed by a change of the bar: without `onSave`, the cleanup removes the listener.
    await m.set(true, false);
    const withoutSave = spy.live;
    taken = pressSave(grid);
    await sleep(60);
    out[`${id}.disposed.no-save-handler`] = {
      removed: shown - withoutSave,
      taken,
      starts: saves.starts,
      delivered: saves.delivered,
      status: status(),
    };

    // Disposed by an unmount of the bar: the editor stays, the listener goes.
    await m.set(true, true);
    const again = spy.live;
    await m.set(false, true);
    const unmounted = spy.live;
    taken = pressSave(grid);
    await sleep(60);
    out[`${id}.disposed.unmounted`] = {
      restored: again - withoutSave,
      removed: again - unmounted,
      taken,
      starts: saves.starts,
      delivered: saves.delivered,
      status: status(),
    };
  } finally {
    mounted?.unmount();
    field.remove();
    spy.restore();
  }
  return out;
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const observed: Observed = {};
  const control: Observed = {};
  for (const bar of BARS) Object.assign(observed, await barRun(host, bar, {}));
  for (const bar of BARS)
    Object.assign(control, await barRun(host, bar, { leakKeyListener: true }));
  return { schema: 1, host, observed, control };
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
