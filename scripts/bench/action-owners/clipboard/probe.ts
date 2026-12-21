// The clipboard and press probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each grid check of the host (`cases.ts`) it mounts the real
// adapter root over the generated workbook, in edit mode for `editable` and in view mode for
// `read-only`, with the grid and the adapter's context menu, and dispatches the check's own
// events at the grid: `copy`, `cut` and `paste` with a fake data transfer, a press, and a
// secondary press. A delayed Paste goes through the toolbar command with a read that the check
// answers. Then each fault of `FAULT_BODIES` runs its checks again with that fault.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed cell
// values of the generated workbook, and no path. Any failure prints the code `probe-failed` only.

import { join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { GridContextMenuRequest } from '../../../../packages/core/src/editor/grid-context-menu.ts';
import {
  clipboardBook,
  FAULT_BODIES,
  pageChecks,
  type ClipboardCheck,
  type Observation,
  type ProbeFault,
} from './cases.ts';
import {
  carried,
  cellContent,
  delayedPaste,
  fire,
  flushEditor,
  outline,
  press,
  refusalOf,
  secondaryPress,
  substituteFonts,
  type Fired,
} from './rig.ts';
import type { Host } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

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

type Mode = 'edit' | 'view';

async function mountReact(mode: Mode): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render, cleanup } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  let editor: XlsxEditorInstance | null = null;
  const view = render(
    h(
      XlsxEditor.Root,
      {
        document: clipboardBook(),
        fonts: substituteFonts(),
        mode,
        onReady: (e: XlsxEditorInstance) => (editor = e),
      },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        h(XlsxEditor.Content),
        h(XlsxEditor.ContextMenu),
        h(XlsxEditor.StatusMessage)
      )
    )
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
      h(
        vue.XlsxEditorRoot!,
        {
          document: clipboardBook(),
          fonts: substituteFonts(),
          mode,
          onReady: (e: XlsxEditorInstance) => (editor = e),
        },
        {
          default: () =>
            h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
              h(vue.XlsxEditorContent!),
              h(vue.XlsxEditorContextMenu!),
              h(vue.StatusMessage!),
            ]),
        }
      ),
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

/** What a check body works with. */
interface Ctx {
  readonly e: XlsxEditorInstance;
  readonly container: HTMLElement;
  readonly scroller: HTMLElement;
  /** A text field of the host page, outside the editor. */
  readonly field: HTMLTextAreaElement;
  readonly fault: ProbeFault | null;
}

/** The observation of an event that the `drop` fault kept from the grid. */
const NOT_FIRED: Fired = { taken: false, text: null, token: false, transfer: { data: new Map() } };

/** Fire the subject's event, unless the `drop` fault keeps it away. */
const subjectFire = (ctx: Ctx, ...args: Parameters<typeof fire>): Fired =>
  ctx.fault === 'drop' ? NOT_FIRED : fire(...args);

/** A capture listener of the host page that cancels the cell editor's copy and cut. */
function cancelText(ctx: Ctx): () => void {
  const stop = (event: Event) => {
    const target = event.target as Element | null;
    if (target?.classList?.contains('xlsx-cell-editor')) event.preventDefault();
  };
  ctx.container.addEventListener('copy', stop, true);
  ctx.container.addEventListener('cut', stop, true);
  return () => {
    ctx.container.removeEventListener('copy', stop, true);
    ctx.container.removeEventListener('cut', stop, true);
  };
}

/** Open the cell editor on B1 with its own text, and select its first two characters. */
function editB1(ctx: Ctx): HTMLTextAreaElement | null {
  if (!ctx.e.select({ row: 0, col: 1 }) || !ctx.e.beginEdit().ok) return null;
  const input = ctx.container.querySelector<HTMLTextAreaElement>('.xlsx-cell-editor');
  if (!input || input.value !== '11') return null;
  input.focus();
  input.setSelectionRange(0, 2);
  return input;
}

/** Select `col` of row 1 on the shown sheet, and give the grid the keyboard. */
function at(ctx: Ctx, col: number): boolean {
  if (!ctx.e.select({ row: 0, col })) return false;
  ctx.scroller.focus();
  return document.activeElement === ctx.scroller;
}

const settle = async (ctx: Ctx) => {
  await sleep(30);
  flushEditor(ctx.e);
};

const refName = (r: GridContextMenuRequest['range']) =>
  r.start.row === r.end.row && r.start.col === r.end.col
    ? String.fromCharCode(65 + r.start.col) + String(r.start.row + 1)
    : 'range';

/** A text node of the host page outside the editor, for the page selection. */
function outsideText(): Text {
  const p = document.createElement('p');
  p.textContent = 'outside';
  document.body.append(p);
  return p.firstChild as Text;
}

/** Secondary press on B1 with `listener` as code of the host page that hears the first notice. */
async function contextPress(ctx: Ctx, listener?: () => void) {
  const requests: GridContextMenuRequest[] = [];
  const off = ctx.e.on('contextMenu', (r) => requests.push(r));
  let heard = false;
  const unsub = listener
    ? ctx.e.subscribe(() => {
        if (heard) return;
        heard = true;
        listener();
      })
    : () => {};
  const canceled = ctx.fault === 'drop' ? false : secondaryPress(ctx.container, 0, 1);
  await settle(ctx);
  unsub();
  off();
  const menu = document.querySelector('[role="menu"]') !== null;
  return { canceled, requests, menu };
}

type Body = (ctx: Ctx) => Promise<Observation | null>;

const BODIES: Readonly<Record<string, Body>> = {
  'copy.grid-write': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const f = subjectFire(ctx, 'copy', ctx.scroller);
    return { taken: f.taken, text: f.text, token: f.token, outline: outline(ctx.e, ctx.container) };
  },
  'copy.text-copy-refuses-earlier-paste': async (ctx) => {
    const input = editB1(ctx);
    if (!input) return null;
    const stop = ctx.fault === 'cancelText' ? cancelText(ctx) : () => {};
    const paste = delayedPaste(ctx.e);
    const f = subjectFire(ctx, 'copy', input);
    await paste.answer('9');
    stop();
    return { taken: f.taken, refusal: refusalOf(ctx.e), draft: ctx.e.snapshot().editText };
  },
  'copy.canceled-text-copy-keeps-paste': async (ctx) => {
    const input = editB1(ctx);
    if (!input) return null;
    const stop = cancelText(ctx);
    const paste = delayedPaste(ctx.e);
    const f = fire('copy', input);
    await paste.answer('9');
    stop();
    return { taken: f.taken, refusal: refusalOf(ctx.e), draft: ctx.e.snapshot().editText };
  },
  'copy.text-copy-ends-cut': async (ctx) => {
    if (!at(ctx, 0)) return null;
    fire('cut', ctx.scroller);
    const input = editB1(ctx);
    if (!input) return null;
    const stop = ctx.fault === 'cancelText' ? cancelText(ctx) : () => {};
    const f = subjectFire(ctx, 'copy', input);
    stop();
    return { taken: f.taken, outline: outline(ctx.e, ctx.container) };
  },
  'copy.unfocused': async (ctx) => {
    if (!ctx.e.select({ row: 0, col: 0 })) return null;
    ctx.field.focus();
    const f = fire('copy', ctx.scroller);
    return { taken: f.taken, text: f.text, outline: outline(ctx.e, ctx.container) };
  },
  'cut.grid-cut': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const f = subjectFire(ctx, 'cut', ctx.scroller);
    const shown = outline(ctx.e, ctx.container);
    return {
      taken: f.taken,
      text: f.text,
      token: f.token,
      outline: shown,
      a1: cellContent(ctx.e, 0, 0, 0),
    };
  },
  'cut.text-cut-ends-cut': async (ctx) => {
    if (!at(ctx, 0)) return null;
    fire('cut', ctx.scroller);
    const input = editB1(ctx);
    if (!input) return null;
    const stop = ctx.fault === 'cancelText' ? cancelText(ctx) : () => {};
    const f = subjectFire(ctx, 'cut', input);
    stop();
    return { taken: f.taken, outline: outline(ctx.e, ctx.container) };
  },
  'cut.canceled-text-cut-keeps-cut': async (ctx) => {
    if (!at(ctx, 0)) return null;
    fire('cut', ctx.scroller);
    const input = editB1(ctx);
    if (!input) return null;
    const stop = cancelText(ctx);
    const f = fire('cut', input);
    stop();
    return { taken: f.taken, outline: outline(ctx.e, ctx.container) };
  },
  'cut.refused': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const f = subjectFire(ctx, 'cut', ctx.scroller);
    const refusal = refusalOf(ctx.e);
    const shown = outline(ctx.e, ctx.container);
    return {
      taken: f.taken,
      text: f.text,
      refusal,
      outline: shown,
      a1: cellContent(ctx.e, 0, 0, 0),
    };
  },
  'cut.unfocused': async (ctx) => {
    if (!ctx.e.select({ row: 0, col: 0 })) return null;
    ctx.field.focus();
    const f = fire('cut', ctx.scroller);
    return { taken: f.taken, refusal: refusalOf(ctx.e), outline: outline(ctx.e, ctx.container) };
  },
  'paste.text': async (ctx) => {
    if (!at(ctx, 2)) return null;
    const f = subjectFire(ctx, 'paste', ctx.scroller, { 'text/plain': '42' });
    const refusal = refusalOf(ctx.e);
    return { taken: f.taken, refusal, c1: cellContent(ctx.e, 0, 0, 2) };
  },
  'paste.moves-cut': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const cut = fire('cut', ctx.scroller);
    if (!at(ctx, 2)) return null;
    const f = subjectFire(ctx, 'paste', ctx.scroller, carried(cut));
    return { taken: f.taken, a1: cellContent(ctx.e, 0, 0, 0), c1: cellContent(ctx.e, 0, 0, 2) };
  },
  'paste.ended-cut-stays': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const cut = fire('cut', ctx.scroller);
    const input = editB1(ctx);
    if (!input) return null;
    const stop = ctx.fault === 'cancelText' ? cancelText(ctx) : () => {};
    fire('copy', input);
    stop();
    ctx.e.cancelEdit();
    if (!at(ctx, 2)) return null;
    const f = fire('paste', ctx.scroller, carried(cut));
    return { taken: f.taken, a1: cellContent(ctx.e, 0, 0, 0), c1: cellContent(ctx.e, 0, 0, 2) };
  },
  'paste.refused': async (ctx) => {
    if (!at(ctx, 2)) return null;
    const f = subjectFire(ctx, 'paste', ctx.scroller, { 'text/plain': '42' });
    const refusal = refusalOf(ctx.e);
    return { taken: f.taken, refusal, c1: cellContent(ctx.e, 0, 0, 2) };
  },
  'paste.host-field': async (ctx) => {
    if (!ctx.e.select({ row: 0, col: 2 })) return null;
    ctx.field.focus();
    const f = fire('paste', ctx.field, { 'text/plain': '42' });
    const refusal = refusalOf(ctx.e);
    return { taken: f.taken, refusal, c1: cellContent(ctx.e, 0, 0, 2) };
  },
  'press.claims-selection': async (ctx) => {
    if (!at(ctx, 0)) return null;
    const selection = document.getSelection();
    if (!selection) return null;
    selection.collapse(outsideText(), 0);
    if (ctx.fault !== 'drop') press(ctx.scroller);
    return { inGrid: !!selection.anchorNode && ctx.scroller.contains(selection.anchorNode) };
  },
  'press.unfocused': async (ctx) => {
    ctx.field.focus();
    const selection = document.getSelection();
    if (!selection) return null;
    selection.collapse(outsideText(), 0);
    press(ctx.scroller);
    return { inGrid: !!selection.anchorNode && ctx.scroller.contains(selection.anchorNode) };
  },
  'contextmenu.opens': async (ctx) => {
    const r = await contextPress(ctx);
    const first = r.requests[0];
    return {
      canceled: r.canceled,
      requests: r.requests.length,
      kind: first?.kind ?? null,
      range: first ? refName(first.range) : null,
      menu: r.menu,
    };
  },
  'contextmenu.listener-moves-selection': async (ctx) => {
    const r = await contextPress(ctx, () => void ctx.e.select({ row: 0, col: 2 }));
    const cell = ctx.e.snapshot().selectionRef;
    return { canceled: r.canceled, requests: r.requests.length, menu: r.menu, cell };
  },
  'contextmenu.listener-shows-sheet': async (ctx) => {
    const r = await contextPress(ctx, () => void ctx.e.setActiveSheet(1));
    const sheet = ctx.e.snapshot().activeSheet;
    return { canceled: r.canceled, requests: r.requests.length, menu: r.menu, sheet };
  },
};

/** Run one check in a fresh root of `host`. A missing body or a failed setup observes nothing. */
async function runCheck(host: Host, check: ClipboardCheck, fault: ProbeFault | null) {
  const body = BODIES[check.body];
  if (!body) return undefined;
  const field = document.createElement('textarea');
  document.body.append(field);
  let mounted: Mounted | null = null;
  try {
    mounted = await (host === 'react' ? mountReact : mountVue)(
      check.state === 'read-only' ? 'view' : 'edit'
    );
    const m = mounted;
    if (!(await until(() => m.editor()?.snapshot().status === 'ready'))) return undefined;
    const e = m.editor()!;
    const scroller = m.container.querySelector<HTMLElement>('.xlsx-scroller');
    if (!scroller) return undefined;
    Object.defineProperty(scroller, 'clientWidth', { configurable: true, get: () => 800 });
    Object.defineProperty(scroller, 'clientHeight', { configurable: true, get: () => 400 });
    await sleep(30);
    flushEditor(e);
    const seen = await body({ e, container: m.container, scroller, field, fault });
    return seen ?? undefined;
  } finally {
    mounted?.unmount();
    field.remove();
    for (const p of document.body.querySelectorAll('p')) p.remove();
    document.getSelection()?.removeAllRanges();
  }
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const observed: Record<string, unknown> = {};
  const faults: Record<ProbeFault, Record<string, unknown>> = { drop: {}, cancelText: {} };
  const checks = pageChecks(host);
  for (const check of checks) observed[check.check] = await runCheck(host, check, null);
  for (const fault of Object.keys(FAULT_BODIES) as ProbeFault[])
    for (const check of checks.filter((k) => FAULT_BODIES[fault].includes(k.body)))
      faults[fault][check.check] = await runCheck(host, check, fault);
  return { schema: 1, host, observed, faults };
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
