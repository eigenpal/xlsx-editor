// The probe of the press on the selection totals, run in its own process because it registers a
// global DOM: `bun probe.ts react|vue`. For each mode it mounts the packaged editor over the
// generated workbook, gives the grid the focus, selects a range, and presses the totals.
//
// The DOM of the probe gives no default action to a press. The probe applies the one that a page
// has: a press that no listener takes, on an element that takes no focus, moves the focus to the
// page. The `native` fault stops the press before it reaches the totals.
//
// It prints one JSON line of observations. It prints no path. Any failure prints the code
// `probe-failed` only.

import { join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { workProbeTestRecorder } from '../../../../packages/core/src/store/work-probe.ts';
import { substituteFonts } from '../clipboard/rig.ts';
import { PAGE_CHECKS, totalsBook, type Fault } from './cases.ts';
import type { Host } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

type Observed = Record<string, unknown>;
type Mode = 'edit' | 'view';

const sleep = (ms: number) => new Promise((r) => setTimeout(r, ms));
async function until(ready: () => boolean, ms = 20_000): Promise<boolean> {
  for (let waited = 0; waited < ms; waited += 20) {
    if (ready()) return true;
    await sleep(20);
  }
  return ready();
}

interface Mounted {
  readonly container: HTMLElement;
  editor(): XlsxEditorInstance | null;
  unmount(): void;
}

async function mountReact(mode: Mode): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  let editor: XlsxEditorInstance | null = null;
  const view = render(
    h(XlsxEditor, {
      document: totalsBook({ error: true }),
      fonts: substituteFonts(),
      mode,
      onReady: (e: XlsxEditorInstance) => (editor = e),
    })
  );
  return {
    container: view.container,
    editor: () => editor,
    unmount() {
      view.unmount();
      cleanup();
    },
  };
}

async function mountVue(mode: Mode): Promise<Mounted> {
  const { createApp, h } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  let editor: XlsxEditorInstance | null = null;
  const host = document.createElement('div');
  document.body.append(host);
  const app = createApp({
    render: () =>
      h(vue.XlsxEditor!, {
        document: totalsBook({ error: true }),
        fonts: substituteFonts(),
        mode,
        onReady: (e: XlsxEditorInstance) => (editor = e),
      }),
  });
  app.mount(host);
  return {
    container: host,
    editor: () => editor,
    unmount() {
      app.unmount();
      host.remove();
    },
  };
}

/** Press `target`, and apply the default action of a page. Returns whether a listener took it. */
function press(target: Element, native: boolean): boolean {
  const stop = (event: Event) => event.stopImmediatePropagation();
  if (native) window.addEventListener('mousedown', stop, true);
  const event = new MouseEvent('mousedown', { bubbles: true, cancelable: true, button: 0 });
  target.dispatchEvent(event);
  if (native) window.removeEventListener('mousedown', stop, true);
  if (!event.defaultPrevented) (document.activeElement as HTMLElement | null)?.blur();
  return event.defaultPrevented;
}

/** The observations of each check of one mode, with `fault`. */
async function run(host: Host, mode: Mode, fault: Fault | null): Promise<Observed> {
  const out: Observed = {};
  const m = await (host === 'react' ? mountReact : mountVue)(mode);
  try {
    if (!(await until(() => m.editor()?.snapshot().status === 'ready'))) return out;
    await sleep(30);
    const editor = m.editor()!;
    const grid = m.container.querySelector('.xlsx-scroller');
    const node = m.container.querySelector('.xlsx-selection-totals');
    if (!grid || !node || editor.snapshot().mode !== mode) return out;
    const work = workProbeTestRecorder();
    const state = mode === 'edit' ? 'editable' : 'read-only';
    for (const k of PAGE_CHECKS.filter((c) => c.adapter === host && c.state === state)) {
      const top = fault === 'elsewhere' ? 1 : 0;
      const [left, right] = k.body === 'number' ? [0, 2] : [3, 3];
      editor.focus();
      editor.select({ row: top, col: left }, { row: top + 2, col: right });
      await sleep(30);
      // A press lands on the number that the pointer is over, or on the text of the reason.
      const target = node.querySelector('bdi') ?? node;
      if (!grid.contains(document.activeElement)) continue;
      work.reset();
      const taken = press(target, fault === 'native');
      await sleep(30);
      out[k.check] = {
        text: node.textContent,
        selection: editor.snapshot().selectionRef,
        taken,
        focus: grid.contains(document.activeElement) ? 'grid' : 'page',
        steps: work.snapshot().selectionTotalSteps,
      };
    }
  } finally {
    m.unmount();
  }
  return out;
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const both = async (fault: Fault | null) => ({
    ...(await run(host, 'edit', fault)),
    ...(await run(host, 'view', fault)),
  });
  return {
    schema: 1,
    host,
    observed: await both(null),
    elsewhere: await both('elsewhere'),
    native: await both('native'),
  };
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
