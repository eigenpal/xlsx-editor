// The bar watch probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each bar (toolbar, menu bar) it mounts the real adapter root
// with that bar over a generated workbook, on the frame model of `page.ts`. It changes the width
// of the bar and of one item, turns `overflow` off and on, and unmounts the bar while the editor
// stays open. The same run repeats with each harness fault.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed draft,
// and no path. Any failure prints the code `probe-failed` only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import {
  BARS,
  CELL,
  DRAFT,
  FAULTS,
  GROWN,
  ITEM_WIDTH,
  NARROW,
  WIDE,
  barBook,
  type Fault,
} from './cases.ts';
import { installPage } from './page.ts';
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

/** One mounted root: `set` shows or hides the bar, with `overflow` on or off. No frame runs. */
interface Mounted {
  editor(): XlsxEditorInstance | null;
  set(show: boolean, overflow: boolean): Promise<void>;
  unmount(): void;
}

async function mountReact(bar: Bar): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const Bar = bar === 'toolbar' ? XlsxEditor.Toolbar : XlsxEditor.Menu;
  const book = barBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const tree = (show: boolean, overflow: boolean) =>
    h(
      XlsxEditor.Root,
      { document: book, fonts: FONTS, onReady },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        show ? h(Bar, { overflow }) : null,
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage)
      )
    );
  const view = render(tree(true, true));
  return {
    editor: () => editor,
    async set(show, overflow) {
      view.rerender(tree(show, overflow));
      await Bun.sleep(30);
    },
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue(bar: Bar): Promise<Mounted> {
  const { createApp, h, nextTick, reactive } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  const Bar = bar === 'toolbar' ? vue.XlsxEditorToolbar! : vue.XlsxEditorMenu!;
  const book = barBook();
  let editor: XlsxEditorInstance | null = null;
  const state = reactive({ show: true, overflow: true });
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
              state.show ? h(Bar, { overflow: state.overflow }) : null,
              h(vue.XlsxEditorContent!),
              h(vue.StatusMessage!),
            ]),
        }
      ),
  });
  app.mount(host);
  return {
    editor: () => editor,
    async set(show, overflow) {
      state.show = show;
      state.overflow = overflow;
      await nextTick();
      await Bun.sleep(30);
    },
    unmount() {
      app.unmount();
      host.remove();
    },
  };
}

/** The observations of one bar in one host, with `fault`. */
async function barRun(host: Host, bar: Bar, fault: Fault | null): Promise<Observed> {
  const out: Observed = {};
  const id = `bar-watch.${host}.${bar}`;
  const page = installPage(bar, fault);
  page.resize(WIDE);
  let mounted: Mounted | null = null;
  try {
    mounted = await (host === 'react' ? mountReact : mountVue)(bar);
    const m = mounted;
    // No frame ran yet, so the bar shows every item that it has.
    for (let i = 0; i < 100 && !page.items(); i++) await Bun.sleep(20);
    const total = page.items();
    const place = () =>
      page.more()
        ? { items: page.items(), more: true }
        : { left: total - page.items(), more: false };
    const settled = async () => {
      const undelivered = await page.settle();
      return { ...place(), once: page.watched() === 1 + page.items(), undelivered };
    };
    const unwatched = async () => {
      const undelivered = await page.settle();
      return { ...place(), watched: page.watched(), undelivered };
    };

    // Active: the size changes after the first measure and before the watch starts.
    if (total === 0) return out;
    page.resize(NARROW);
    const before = { ...place(), watched: page.watched() };
    out[`${id}.active.next-frame`] = { before, after: await settled() };

    // Active: an edit is open while the width changes.
    for (let i = 0; i < 2000 && m.editor()?.snapshot().status !== 'ready'; i++) await page.frame();
    const editor = m.editor();
    if (!editor || !editor.select(CELL) || !editor.beginEdit(DRAFT).ok) return out;
    const edit = () => ({
      draft: editor.snapshot().editText ?? null,
      status: editor.snapshot().status,
    });
    const steps: unknown[] = [];
    for (const width of [WIDE, NARROW, WIDE, NARROW]) {
      page.resize(width);
      steps.push(await settled());
    }
    out[`${id}.active.resize`] = { bar: steps, ...edit() };

    // Active: one item grows and shrinks. The bar keeps its width.
    page.resize(WIDE);
    await page.settle();
    page.resizeItem(0, GROWN);
    const grown = await settled();
    page.resizeItem(0, ITEM_WIDTH);
    out[`${id}.active.item`] = { grown, back: await settled() };

    // Disposed by a change of the bar: without `overflow`, no watch is left.
    await m.set(true, false);
    const off = await unwatched();
    page.resize(NARROW);
    const narrow = await unwatched();
    await m.set(true, true);
    out[`${id}.disposed.overflow-off`] = { off, narrow, on: await settled() };

    // Disposed by an unmount of the bar: the editor stays, with its open edit.
    const live = page.watched() > 0;
    let started = page.started();
    await m.set(false, true);
    page.resize(WIDE);
    let undelivered = await page.settle();
    out[`${id}.disposed.unmounted`] = {
      live,
      watched: page.watched(),
      started: page.started() - started,
      undelivered,
      ...edit(),
    };

    // Disposed before the first frame of the watch: the frame must not start it.
    started = page.started();
    await m.set(true, true);
    const shown = page.items() > 0;
    await m.set(false, true);
    undelivered = await page.settle();
    out[`${id}.disposed.before-frame`] = {
      mounted: shown,
      watched: page.watched(),
      started: page.started() - started,
      undelivered,
      ...edit(),
    };
  } finally {
    mounted?.unmount();
    page.restore();
  }
  return out;
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const run = async (fault: Fault | null) => {
    const out: Observed = {};
    for (const bar of BARS) Object.assign(out, await barRun(host, bar, fault));
    return out;
  };
  const observed = await run(null);
  const controls: Record<string, Observed> = {};
  for (const fault of FAULTS) controls[fault] = await run(fault);
  return { schema: 1, host, observed, controls };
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
