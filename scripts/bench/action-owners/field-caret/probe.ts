// The field caret probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each check of the host (`cases.ts`) it mounts the real adapter
// root over the generated workbook, with the formula bar and the grid, in the document or in a
// shadow root, on the page model of `page.ts`. It selects a cell through the editor, puts the
// field where the check starts, and sends the event to the element that a user presses. Then each
// fault of a check runs that check again.
//
// It prints one JSON line of observations: offsets, scrolls, counts and states. It prints no
// workbook text and no path. Any failure prints the code `probe-failed` only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import {
  ASIDE,
  BETWEEN,
  FAULTS,
  LINE,
  RIGHT_TO_LEFT_CELL,
  TWO_LINES,
  TWO_LINES_CELL,
  TYPED,
  caretBook,
  fieldCaretChecks,
  perFault,
  type Fault,
  type FieldCaretCheck,
  type Observed,
} from './cases.ts';
import { installPage, type Page } from './page.ts';
import type { Host } from './subjects.ts';

if (!GlobalRegistrator.isRegistered) GlobalRegistrator.register();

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
  for (let waited = 0; waited < ms; waited += 10) {
    if (ready()) return true;
    await sleep(10);
  }
  return ready();
}

type Mode = 'edit' | 'view';
/** One mounted root. `show` mounts or unmounts its formula bar and leaves the editor open. */
interface Mounted {
  editor(): XlsxEditorInstance | null;
  show(bar: boolean): Promise<void>;
  unmount(): void;
}

async function mountReact(at: HTMLElement, mode: Mode): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { createRoot } = await import('react-dom/client');
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  const book = caretBook();
  let editor: XlsxEditorInstance | null = null;
  const onReady = (e: XlsxEditorInstance) => (editor = e);
  const root = createRoot(at);
  const draw = (bar: boolean) =>
    root.render(
      h(
        XlsxEditor.Root,
        { document: book, fonts: FONTS, mode, onReady },
        h(
          XlsxEditor.Viewport,
          { style: { height: 400 } },
          bar ? h(XlsxEditor.FormulaBar) : null,
          h(XlsxEditor.Content),
          h(XlsxEditor.StatusMessage)
        )
      )
    );
  draw(true);
  return {
    editor: () => editor,
    async show(bar) {
      draw(bar);
      await sleep(30);
    },
    unmount: () => root.unmount(),
  };
}

async function mountVue(at: HTMLElement, mode: Mode): Promise<Mounted> {
  const { createApp, h, nextTick, shallowRef } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const vue = (await import(entry)) as Record<string, import('vue').Component>;
  const book = caretBook();
  let editor: XlsxEditorInstance | null = null;
  const shown = shallowRef(true);
  const app = createApp({
    render: () =>
      h(
        vue.XlsxEditorRoot!,
        { document: book, fonts: FONTS, mode, onReady: (e: XlsxEditorInstance) => (editor = e) },
        {
          default: () =>
            h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
              shown.value ? h(vue.FormulaBar!) : null,
              h(vue.XlsxEditorContent!),
              h(vue.StatusMessage!),
            ]),
        }
      ),
  });
  app.mount(at);
  return {
    editor: () => editor,
    async show(bar) {
      shown.value = bar;
      await nextTick();
      await sleep(30);
    },
    unmount: () => app.unmount(),
  };
}

interface Ctx {
  readonly page: Page;
  readonly fault: Fault | null;
  readonly m: Mounted;
  readonly e: XlsxEditorInstance;
  /** The element of the bar or the grid that `selector` finds in the mounted root. */
  find<T extends HTMLElement>(selector: string): T | null;
  field(): HTMLTextAreaElement;
}

const settle = () => sleep(30);

/** Select `cell`, give the keyboard to the grid or the field, and put the field in a place. */
async function start(
  ctx: Ctx,
  cell: { row: number; col: number },
  keyboard: 'grid' | 'field',
  caret: readonly [number, number, ('forward' | 'backward')?],
  [top, left]: readonly [number, number]
) {
  const other = cell === TWO_LINES_CELL ? RIGHT_TO_LEFT_CELL : TWO_LINES_CELL;
  if (!ctx.e.select(other) || !ctx.e.select(cell)) throw new Error('no cell');
  await settle();
  const field = ctx.field();
  if (keyboard === 'field') field.focus();
  else ctx.e.focus();
  field.setSelectionRange(...caret);
  await settle();
  // A wheel or a drag moves the field last.
  field.scrollTop = top;
  field.scrollLeft = left;
  if (ctx.page.place(field).keyboard !== (keyboard === 'field')) throw new Error('no keyboard');
  return field;
}

const boxOf = (ctx: Ctx) => ctx.find('.xlsx-cell-content-box')!;

type Body = (ctx: Ctx) => Promise<unknown>;

const PRESS: Readonly<Record<string, Body>> = {
  'line-count': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'grid', [0, 0], [LINE, 0]);
    ctx.page.mouse('mousedown', ctx.find('.xlsx-cell-content-lines')!);
    await settle();
    return ctx.page.place(field);
  },
  'shadow-extend': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'field', [1, 1], [LINE, 0]);
    ctx.page.mouse('mousedown', boxOf(ctx), { shiftKey: true });
    await settle();
    return ctx.page.place(field);
  },
  'right-to-left': async (ctx) => {
    const field = await start(ctx, RIGHT_TO_LEFT_CELL, 'grid', [0, 0], [0, 0]);
    ctx.page.mouse('mousedown', boxOf(ctx));
    await settle();
    return ctx.page.place(field);
  },
  ignored: async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'grid', [1, 1], [LINE, ASIDE]);
    ctx.page.mouse('mousedown', boxOf(ctx), { button: ctx.fault === 'swap' ? 0 : 2 });
    ctx.page.mouse('mousedown', field);
    await settle();
    return ctx.page.place(field);
  },
  'next-key': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'grid', [27, 27], [0, 0]);
    ctx.page.mouse('mousedown', ctx.find('.xlsx-cell-content-lines')!);
    field.dispatchEvent(
      new KeyboardEvent('keydown', {
        key: 'Enter',
        altKey: true,
        bubbles: true,
        cancelable: true,
        composed: true,
      })
    );
    await settle();
    const { editing, editText } = ctx.e.snapshot();
    const text = editing ? (editText ?? '') : field.value;
    return {
      ...ctx.page.place(field),
      editing,
      lines: text.split('\n').length,
      length: text.length,
    };
  },
};

/** A release in the text. The field keeps the scroll of the drag until the event. */
const release =
  (caret: readonly [number, number, 'backward'?], keyboard: 'grid' | 'field'): Body =>
  async (ctx) => {
    const holder = ctx.fault === 'swap' ? 'field' : keyboard;
    const field = await start(ctx, TWO_LINES_CELL, holder, caret, [BETWEEN, ASIDE]);
    ctx.page.mouse('mouseup', field);
    // Read at once: no later event or render can take the credit.
    return ctx.page.place(field);
  };
const RELEASE: Readonly<Record<string, Body>> = {
  'whole-line': release([3, 3], 'field'),
  'long-line': release([27, 27], 'field'),
  'shadow-backward': release([1, 27, 'backward'], 'field'),
  'no-keyboard': release([3, 3], 'grid'),
};

const CLEANUP: Readonly<Record<string, Body>> = {
  follows: async (ctx) => {
    const follow = async () => {
      const field = await start(ctx, TWO_LINES_CELL, 'field', [3, 3], [BETWEEN, 0]);
      const listening = ctx.page.listening();
      const heard = ctx.page.selectionChange();
      return { listening, heard, top: field.scrollTop };
    };
    const first = await follow();
    const old = ctx.field();
    if ((await ctx.e.load(caretBook())).status !== 'ready') return undefined;
    // The bar mounts another field for the other workbook.
    if (!(await until(() => ctx.find('textarea.xlsx-cell-content') !== null))) return undefined;
    if (ctx.field() === old) return undefined;
    return { first, loaded: await follow() };
  },
  composing: async (ctx) => {
    const { page, e } = ctx;
    const field = await start(ctx, TWO_LINES_CELL, 'field', [27, 27], [LINE, 0]);
    field.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true }));
    field.value = TWO_LINES + 'd';
    field.dispatchEvent(new InputEvent('input', { bubbles: true, isComposing: true }));
    await settle();
    const before = { listening: page.listening(), composing: e.snapshot().composing };
    let ended: unknown = null;
    const off = e.subscribe(() => {
      if (ended || e.snapshot().composing) return;
      ended = { listening: page.listening(), connected: field.isConnected };
    });
    await ctx.m.show(false);
    off();
    const { composing, editing, editText, status } = e.snapshot();
    return { before, ended, after: { composing, editing, length: editText?.length ?? 0, status } };
  },
  silent: async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'field', [3, 3], [BETWEEN, 0]);
    await ctx.m.show(false);
    if (field.isConnected) return undefined;
    const listening = ctx.page.listening();
    const heard = ctx.page.selectionChange();
    return { listening, heard, top: field.scrollTop, status: ctx.e.snapshot().status };
  },
  again: async (ctx) => {
    const { page, m } = ctx;
    const shown = page.listening();
    await m.show(false);
    const hidden = page.listening();
    await m.show(true);
    const back = page.listening();
    m.unmount();
    await settle();
    return { shown, hidden, back, closed: page.listening(), heard: page.selectionChange() };
  },
};

/** Send `key` to the element with the focus. Returns its text field when the browser acts on it. */
function keydown(key: string, shiftKey = false): HTMLTextAreaElement | null {
  const el = document.activeElement!;
  const init = { key, shiftKey, bubbles: true, cancelable: true, composed: true };
  if (!el.dispatchEvent(new KeyboardEvent('keydown', init))) return null;
  return el.matches('textarea') ? (el as HTMLTextAreaElement) : null;
}

/** Type a key as a browser does: `keydown`, the text at the caret, and `input`. Read the edit. */
async function typeNext({ e }: Ctx) {
  const el = keydown(TYPED);
  if (el) {
    el.setRangeText(TYPED, el.selectionStart, el.selectionEnd, 'end');
    el.dispatchEvent(new InputEvent('input', { bubbles: true }));
  }
  await settle();
  const { editing, editText } = e.snapshot();
  const [first = '', second = ''] = (editText ?? '').split('\n');
  return { editing, lines: [first.length, second.length] };
}

/** Change the selection of the page, and read the field at once: a later event shows a line too. */
function change(ctx: Ctx, field: HTMLTextAreaElement) {
  const listening = ctx.page.listening();
  const heard = ctx.page.selectionChange();
  return { listening, heard, top: field.scrollTop };
}

/** Arrow down in `field`, with the keyboard and line 1 in view. Its scroll stays at line 1. */
function arrowDown(ctx: Ctx, field: HTMLTextAreaElement) {
  if (keydown('ArrowDown') !== field) throw new Error('no caret move');
  const second = field.value.indexOf('\n') + 1;
  field.setSelectionRange(second, second);
  field.scrollTop = 0;
  return change(ctx, field);
}

/** Unmount and mount the bar. The document has another field then. */
async function replaceBar(ctx: Ctx, old: HTMLTextAreaElement) {
  old.scrollTop = BETWEEN;
  await ctx.m.show(false);
  await ctx.m.show(true);
  if (ctx.field() === old || old.isConnected) throw new Error('no new field');
  return ctx.field();
}

/** Unmount the bar, give the keyboard to the editor as a host does, and type. */
async function withoutBar(ctx: Ctx, field: HTMLTextAreaElement) {
  field.setSelectionRange(3, 3);
  field.scrollTop = BETWEEN;
  await ctx.m.show(false);
  if (field.isConnected) return undefined;
  const seen = change(ctx, field);
  ctx.e.focus();
  return { ...seen, ...(await typeNext(ctx)) };
}

const LISTENER: Readonly<Record<string, Body>> = {
  'arrow-key': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'field', [0, 0], [0, 0]);
    return { ...arrowDown(ctx, field), ...(await typeNext(ctx)) };
  },
  'extend-up': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'field', [3, 3], [LINE, 0]);
    if (keydown('ArrowUp', true) !== field) throw new Error('no caret move');
    field.setSelectionRange(0, 3, 'backward');
    field.scrollTop = LINE;
    return { ...change(ctx, field), ...(await typeNext(ctx)) };
  },
  'grid-key': async (ctx) => {
    const holder = ctx.fault === 'swap' ? 'field' : 'grid';
    const field = await start(ctx, TWO_LINES_CELL, holder, [3, 3], [BETWEEN, 0]);
    return { ...change(ctx, field), ...(await typeNext(ctx)) };
  },
  'host-key': async (ctx) => {
    const holder = ctx.fault === 'swap' ? 'field' : 'grid';
    const field = await start(ctx, TWO_LINES_CELL, holder, [3, 3], [BETWEEN, 0]);
    const note = document.body.appendChild(document.createElement('textarea'));
    if (ctx.fault !== 'swap') note.focus();
    const seen = change(ctx, field);
    return { ...seen, ...(await typeNext(ctx)), host: note.value.length };
  },
  'new-field': async (ctx) => {
    const old = await start(ctx, TWO_LINES_CELL, 'field', [3, 3], [0, 0]);
    await replaceBar(ctx, old);
    const field = await start(ctx, TWO_LINES_CELL, 'field', [0, 0], [0, 0]);
    const seen = arrowDown(ctx, field);
    return { ...seen, old: old.scrollTop, ...(await typeNext(ctx)) };
  },
  'same-edit': async (ctx) => {
    const old = await start(ctx, TWO_LINES_CELL, 'field', [0, 0], [0, 0]);
    await typeNext(ctx);
    const field = await replaceBar(ctx, old);
    field.focus();
    field.setSelectionRange(0, 0);
    const seen = arrowDown(ctx, field);
    return { ...seen, old: old.scrollTop, ...(await typeNext(ctx)) };
  },
  'open-edit': async (ctx) => {
    const field = await start(ctx, TWO_LINES_CELL, 'field', [27, 27], [0, 0]);
    await typeNext(ctx);
    return withoutBar(ctx, field);
  },
  'no-edit': async (ctx) =>
    withoutBar(ctx, await start(ctx, TWO_LINES_CELL, 'field', [3, 3], [0, 0])),
};

const BODIES = { press: PRESS, release: RELEASE, cleanup: CLEANUP, listener: LISTENER };
const EVENT = {
  press: 'mousedown',
  release: 'mouseup',
  cleanup: 'selectionchange',
  listener: 'selectionchange',
};
/** The checks that run in a shadow root. */
const SHADOW = new Set(['shadow-extend', 'shadow-backward', 'again']);

/** Run one check in a fresh root. A failed setup observes nothing. */
async function runCheck(check: FieldCaretCheck, fault: Fault | null): Promise<unknown> {
  const body = BODIES[check.part][check.name];
  if (!body) return undefined;
  const page = installPage(fault, EVENT[check.part]);
  const host = document.createElement('div');
  document.body.append(host);
  const root = SHADOW.has(check.name) ? host.attachShadow({ mode: 'open' }) : host;
  const at = document.createElement('div');
  root.append(at);
  let mounted: Mounted | null = null;
  try {
    const mode = check.state === 'read-only' ? 'view' : 'edit';
    const m = await (check.host === 'react' ? mountReact : mountVue)(at, mode);
    mounted = m;
    const find = <T extends HTMLElement>(selector: string) => root.querySelector<T>(selector);
    const field = () => find<HTMLTextAreaElement>('textarea.xlsx-cell-content');
    if (!(await until(() => m.editor()?.snapshot().status === 'ready' && field() !== null)))
      return undefined;
    return await body({ page, fault, m, e: m.editor()!, find, field: () => field()! });
  } finally {
    mounted?.unmount();
    await sleep(10);
    page.restore();
    document.body.replaceChildren();
  }
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const checks = fieldCaretChecks().filter((k) => k.host === (host as Host));
  const observed: Observed = {};
  for (const check of checks) observed[check.check] = await runCheck(check, null);
  const controls = perFault((): Observed => ({}));
  for (const fault of FAULTS)
    for (const check of checks.filter((k) => k.faults.includes(fault)))
      controls[fault][check.check] = await runCheck(check, fault);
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
