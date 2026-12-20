// The cell text probe, run in its own process because it registers a global DOM:
// `bun probe.ts react|vue`. For each page check of the host (`cases.ts`) it mounts the real
// adapter root over the generated workbook in edit mode, with the toolbar and the grid. The
// dialog checks open the number format dialog through the number format list and its last item,
// and read its preview. The cell editor checks open an edit, commit a text that the store
// refuses, and unmount the root. Then each fault of `FAULT_BODIES` runs its checks again with
// that fault.
//
// It prints one JSON line of observations. It prints no workbook text other than the fixed cell
// values of the generated workbooks, and no path. Any failure prints the code `probe-failed` only.

import { spyOn } from 'bun:test';
import * as format from '@xlsx-editor.dev/core/editor';
import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { GlobalRegistrator } from '@happy-dom/global-registrator';
import { CellEditor } from '../../../../packages/core/src/editor/cell-editor.ts';
import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import {
  DIRECT,
  DRAFT,
  MOVE,
  RETRY,
  ROW,
  SIZE,
  TARGET,
  FAULT_BODIES,
  FAULTS,
  otherBook,
  pageChecks,
  REFUSAL,
  textBook,
  type Observation,
  type ProbeFault,
  type TextCheck,
} from './cases.ts';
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

let font: Uint8Array | undefined;
/** The packaged substitute face, read as bytes, so no check fetches a font. */
function substituteFonts(): FontSource[] {
  const pkg = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(import.meta.dir, '../../../../packages/core/src')
  );
  font ??= new Uint8Array(readFileSync(join(dirname(pkg), 'assets/Carlito-Regular.ttf')));
  return [{ family: 'Carlito', bold: false, italic: false, bytes: font, origin: 'substitute' }];
}

interface Mounted {
  editor(): XlsxEditorInstance | null;
  /** Unmount the root once: a second call does nothing. */
  unmount(): void;
}

async function mountReact(bytes: Uint8Array): Promise<Mounted> {
  const { createElement: h } = await import('react');
  const { render } = await import('@testing-library/react');
  // The editor's own updates run outside `act`, as in a page.
  (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
  const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
  let editor: XlsxEditorInstance | null = null;
  const view = render(
    h(
      XlsxEditor.Root,
      {
        document: bytes,
        fonts: substituteFonts(),
        mode: 'edit',
        onReady: (e: XlsxEditorInstance) => (editor = e),
      },
      h(
        XlsxEditor.Viewport,
        { style: { height: 400 } },
        h(XlsxEditor.Toolbar),
        h(XlsxEditor.Content),
        h(XlsxEditor.StatusMessage)
      )
    )
  );
  let mounted = true;
  return {
    editor: () => editor,
    unmount() {
      if (!mounted) return;
      mounted = false;
      view.unmount();
      view.container.remove();
    },
  };
}

async function mountVue(bytes: Uint8Array): Promise<Mounted> {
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
          document: bytes,
          fonts: substituteFonts(),
          mode: 'edit',
          onReady: (e: XlsxEditorInstance) => (editor = e),
        },
        {
          default: () =>
            h(vue.XlsxEditorViewport!, { style: { height: '400px' } }, () => [
              h(vue.XlsxEditorToolbar!),
              h(vue.XlsxEditorContent!),
              h(vue.StatusMessage!),
            ]),
        }
      ),
  });
  app.mount(host);
  let mounted = true;
  return {
    editor: () => editor,
    unmount() {
      if (!mounted) return;
      mounted = false;
      app.unmount();
      host.remove();
    },
  };
}

/** Mount a root of `host` over `bytes`, and wait for its workbook. Null when it does not open. */
async function mount(host: Host, bytes: Uint8Array): Promise<Mounted | null> {
  const m = await (host === 'react' ? mountReact : mountVue)(bytes);
  if (!(await until(() => m.editor()?.snapshot().status === 'ready'))) {
    m.unmount();
    return null;
  }
  for (const scroller of document.querySelectorAll<HTMLElement>('.xlsx-scroller')) {
    Object.defineProperty(scroller, 'clientWidth', { configurable: true, get: () => SIZE.width });
    Object.defineProperty(scroller, 'clientHeight', { configurable: true, get: () => SIZE.height });
  }
  await settle(m.editor()!);
  return m;
}

const settle = async (e: XlsxEditorInstance) => {
  await sleep(30);
  flushEditor(e);
  await sleep(10);
};

/** A real click, as the testing library fires it. */
async function click(selector: string): Promise<boolean> {
  const { fireEvent } = await import('@testing-library/react');
  const el = document.querySelector<HTMLElement>(selector);
  if (!el) return false;
  fireEvent.click(el);
  await sleep(20);
  return true;
}

/** Select A`row + 1`, and open the number format dialog through the list and its last item. */
async function openDialog(e: XlsxEditorInstance, row: number): Promise<boolean> {
  if (!e.select({ row, col: TARGET.col })) return false;
  await settle(e);
  return openFormatList();
}

async function openFormatList(): Promise<boolean> {
  if (!(await click('.xlsx-editor [data-slot="number.format"]'))) return false;
  return click('[data-list-more][data-slot="number.custom"]');
}

/** What the dialog shows: whether it is open, its preview, and whether that is the sample. */
function dialogState() {
  const dialog = document.querySelector('.xlsx-dialog');
  return {
    open: dialog !== null,
    preview: dialog?.querySelector('output')?.textContent ?? null,
    sample: dialog?.querySelector('[id$="-sample"]') != null,
  };
}

/** The cell editors of the page: the inputs and the refusal texts. */
function editorCounts(): Readonly<Record<string, number>> {
  return {
    inputs: document.querySelectorAll('.xlsx-cell-editor').length,
    reasons: document.querySelectorAll('[id^="xlsx-cell-refusal-"]').length,
  };
}

/** {@link editorCounts}, with the marks of the first input: invalid, and the text it names. */
function editorState(): Readonly<Record<string, unknown>> {
  const input = document.querySelector('.xlsx-cell-editor');
  const named = input?.getAttribute('aria-describedby') ?? '';
  return {
    ...editorCounts(),
    invalid: input?.getAttribute('aria-invalid') ?? null,
    described: named.startsWith('xlsx-cell-refusal-') && document.getElementById(named) !== null,
  };
}

function watchRemoval(input: Element, refused: boolean) {
  const id = input.getAttribute('aria-describedby');
  const reason = id ? input.ownerDocument.getElementById(id) : null;
  const attached = input.parentNode !== null && (!refused || !!reason?.parentNode);
  return () =>
    attached &&
    input.parentNode === null &&
    (!reason || reason.parentNode === null) &&
    !input.hasAttribute('aria-invalid') &&
    !input.hasAttribute('aria-describedby');
}

// An adapter normally ends the edit before it disposes the editor. Exercise disposal
// with an open refusal too, while the stage remains in the document.
function disposeOpen(): boolean {
  const stage = document.createElement('div');
  document.body.append(stage);
  try {
    let changes = 0;
    const field = new CellEditor(stage, 'Entry', {
      commit: () => false,
      cancel() {},
      change() {
        changes++;
      },
      reveal() {},
    });
    field.open(DIRECT.text, 'enter', false);
    field.describeRefusal(DIRECT.refusal);
    const removed = watchRemoval(field.input, true);
    field.dispose();
    changes = 0;
    field.input.dispatchEvent(new Event('input'));
    return removed() && changes === 0;
  } finally {
    stage.remove();
  }
}

/** Open an edit of A1 with a formula that does not read, and commit it: the store refuses it. */
async function refusedEdit(e: XlsxEditorInstance): Promise<string | null> {
  if (!e.select(TARGET) || !e.beginEdit(DRAFT).ok) return null;
  const result = e.commitEdit();
  await settle(e);
  return result.ok ? 'committed' : result.refusal.code;
}

interface Ctx {
  readonly m: Mounted;
  readonly e: XlsxEditorInstance;
  readonly fault: ProbeFault | null;
  /** Mount another root, which the check unmounts at its end. */
  more(bytes: Uint8Array): Promise<Mounted | null>;
}

type Body = (ctx: Ctx, name: string) => Promise<Observation | null>;

const BODIES: Readonly<Record<string, Body>> = {
  'dialog.active': async ({ e, fault }, name) => {
    const row = ROW[name];
    if (row === undefined) return null;
    if (!(await openDialog(e, row + (fault === 'elsewhere' ? 1 : 0)))) return null;
    return dialogState();
  },
  'dialog.inactive': async ({ e, fault }, name) => {
    const original = format.previewNumberFormat;
    let track = false;
    let idle = 0;
    const preview = spyOn(format, 'previewNumberFormat').mockImplementation((editor, code) => {
      if (track && !dialogState().open) idle++;
      return original(editor, code);
    });
    try {
      if (!(await openDialog(e, TARGET.row)) || !dialogState().open || !preview.mock.calls.length)
        return null;
      track = true;
      if (fault !== 'keep') {
        const loaded = await e.load(otherBook(fault === 'absent'));
        if (loaded.status !== 'ready') return null;
      }
      await settle(e);
      preview.mockClear();
      if (fault !== 'keep' && !e.select(MOVE)) return null;
      if (fault === 'inactive') format.previewNumberFormat(e, '0');
      await settle(e);
      const reopen = name === 'replaced-reads-new' && fault !== 'keep';
      if (reopen) {
        if (!e.select(TARGET)) return null;
        await settle(e);
        track = false;
        preview.mockClear();
        if (!(await openFormatList())) return null;
      }
      return {
        ...dialogState(),
        status: e.snapshot().status,
        idle,
        reopened: reopen && preview.mock.calls.length > 0,
      };
    } finally {
      preview.mockRestore();
    }
  },
  'dispose.active': async ({ m, e, fault }, name) => {
    const refusal = name === 'refused' ? await refusedEdit(e) : null;
    const before = editorState();
    const removed = watchRemoval(document.querySelector('.xlsx-cell-editor')!, name === 'refused');
    if (fault !== 'keep') m.unmount();
    await sleep(30);
    return { refusal, before, removed: removed(), direct: disposeOpen(), after: editorCounts() };
  },
  'dispose.disposed': async ({ m, e, fault, more }, name): Promise<Observation | null> => {
    if ((await refusedEdit(e)) !== REFUSAL) return null;
    if (fault !== 'keep') m.unmount();
    await sleep(30);
    if (name === 'after') {
      e.destroy();
      const begun = e.beginEdit(RETRY).ok;
      await sleep(30);
      return { begun, status: e.snapshot().status, after: editorCounts() };
    }
    const next = await more(textBook());
    if (!next) return null;
    const refusal = await refusedEdit(next.editor()!);
    return { refusal, after: editorState() };
  },
};

/** Run one check in a fresh root of `host`. A missing body or a failed setup observes nothing. */
async function runCheck(host: Host, check: TextCheck, fault: ProbeFault | null) {
  const [area, state, name] = check.body.split('.');
  const body = BODIES[`${area}.${state}`];
  if (!body || !name) return undefined;
  const roots: Mounted[] = [];
  try {
    const m = await mount(host, textBook(fault === 'absent'));
    if (!m) return undefined;
    roots.push(m);
    const more = async (bytes: Uint8Array) => {
      const next = await mount(host, bytes);
      if (next) roots.push(next);
      return next;
    };
    const seen = await body({ m, e: m.editor()!, fault, more }, name);
    return seen ?? undefined;
  } finally {
    for (const r of roots) r.unmount();
    document.body.replaceChildren();
    await sleep(10);
  }
}

async function main(host: string | undefined) {
  if (host !== 'react' && host !== 'vue') throw new Error('unknown host');
  const observed: Record<string, unknown> = {};
  const faults: Record<ProbeFault, Record<string, unknown>> = {
    absent: {},
    elsewhere: {},
    walk: {},
    inactive: {},
    keep: {},
  };
  const checks = pageChecks(host);
  for (const check of checks) observed[check.check] = await runCheck(host, check, null);
  for (const fault of FAULTS)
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
export { mount, openDialog, settle, dialogState };
