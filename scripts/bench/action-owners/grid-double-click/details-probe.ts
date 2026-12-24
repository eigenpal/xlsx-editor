// The child process of the "Message details" checks of each adapter (`details-adapters.ts`), which
// registers a global DOM:
//
//   bun scripts/bench/action-owners/grid-double-click/details-probe.ts react|vue
//
// Each case mounts the packaged editor of the adapter, and sends the mouse and key events of a
// browser to its own controls. This DOM moves no focus for a press, so `press` moves it as a browser
// does, when the press is not prevented. A fault changes the harness only, never the source.
//
// stdout: one JSON line, `ButtonOutput`. A case that cannot run gives the exit status 1.

import { join } from 'node:path';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { settle } from '../cell-text/probe.ts';
import { FONTS } from '../submenu/mount.ts';
import { ADAPTERS, clickWorkbook, type ClickAdapter } from './cases.ts';
import {
  BUTTON_CASES,
  DRAFT,
  detailsWorkbook,
  type ButtonCase,
  type ButtonFault,
  type ButtonOutput,
  type Seen,
  type Setup,
  type Step,
} from './details-adapters.ts';

interface Props {
  readonly document: Uint8Array;
  readonly fonts: typeof FONTS;
  readonly onReady: (editor: XlsxEditorInstance) => void;
}

/** Mounts the packaged editor, and gives the function that removes it. */
async function mount(adapter: ClickAdapter, props: Props): Promise<() => void> {
  if (adapter === 'react') {
    const { createElement } = await import('react');
    const { render } = await import('@testing-library/react');
    // The editor's own updates run outside `act`, as in a page.
    (globalThis as { IS_REACT_ACT_ENVIRONMENT?: boolean }).IS_REACT_ACT_ENVIRONMENT = false;
    const { XlsxEditor } = await import('../../../../packages/react/src/index.ts');
    return render(createElement(XlsxEditor, props)).unmount;
  }
  const { createApp } = await import('vue');
  // A path at run time: the Vue sources take the JSX settings of their own package.
  const entry = join(import.meta.dir, '../../../../packages/vue/src/index.ts');
  const { XlsxEditor } = (await import(entry)) as { XlsxEditor: import('vue').Component };
  const host = document.createElement('div');
  document.body.append(host);
  const app = createApp(XlsxEditor, { ...props });
  app.mount(host);
  return () => app.unmount();
}

const find = (css: string) => document.querySelector<HTMLElement>(css);
const MORE = '.xlsx-status-more';
const FOCUS: readonly (readonly [string, Seen['focus']])[] = [
  ['.xlsx-scroller', 'grid'],
  ['.xlsx-cell-editor', 'editor'],
  ['.xlsx-cell-content', 'bar'],
  [MORE, 'button'],
  ['body', 'page'],
];

/** Brings the editor to the start of a case. */
async function start(editor: XlsxEditorInstance, setup: Setup): Promise<void> {
  editor.focus();
  editor.select({ row: 0, col: 0 });
  // The result of the formula in C1 is stale now.
  if (setup !== 'fits' && !(editor.beginEdit('5').ok && editor.commitEdit().ok))
    throw new Error('edit');
  if (setup === 'view' && !editor.setMode('view')) throw new Error('view');
  if (setup === 'start' && !editor.beginEdit('=').ok) throw new Error('formula start');
  if (setup === 'draft' || setup === 'fits') {
    if (!editor.beginEdit(DRAFT).ok || editor.commitEdit().ok) throw new Error('draft');
  }
  await settle(editor);
}

/** The event that a fault stops before the editor hears it, and where. */
const STOPS: Partial<Record<ButtonFault, readonly [type: string, on: string]>> = {
  'click-lost': ['click', MORE],
  'press-lost': ['mousedown', '.xlsx-status-strip'],
  'key-lost': ['keydown', '.xlsx-formula-bar'],
};

/** Counts the listeners that the document gets from now on. A fault drops or keeps some. */
function watchDocument(fault: ButtonFault | null) {
  const held = new Set<unknown>();
  const { addEventListener: add, removeEventListener: remove } = document;
  let keys = 0;
  document.addEventListener = ((type: string, run: never, options: never) => {
    // The texts add their own key listener first, and the one for Escape after it.
    if (type === 'keydown') {
      keys += 1;
      if (fault === 'deaf-escape' || (fault === 'deaf' && keys === 1)) return;
    }
    held.add(run);
    add.call(document, type, run, options);
  }) as typeof add;
  document.removeEventListener = ((type: string, run: never, options: never) => {
    if (held.has(run) && fault === 'listeners-kept') return;
    held.delete(run);
    remove.call(document, type, run, options);
  }) as typeof remove;
  const observers = MutationObserver.prototype;
  const { disconnect } = observers;
  if (fault === 'watch-kept') observers.disconnect = () => {};
  const stop = fault ? STOPS[fault] : undefined;
  const onStop = (e: Event) => {
    if ((e.target as Element).closest?.(stop![1])) e.stopImmediatePropagation();
  };
  if (stop) window.addEventListener(stop[0], onStop, true);
  return {
    count: () => held.size,
    restore() {
      for (const name of ['addEventListener', 'removeEventListener'] as const)
        delete (document as Partial<Document>)[name];
      observers.disconnect = disconnect;
      if (stop) window.removeEventListener(stop[0], onStop, true);
    },
  };
}

/** A press of the mouse, with the focus that a browser gives. */
function press(el: HTMLElement): void {
  const send = (Type: typeof MouseEvent, type: string) =>
    el.dispatchEvent(new Type(type, { bubbles: true, cancelable: true, composed: true }));
  send(PointerEvent, 'pointerdown');
  if (send(MouseEvent, 'mousedown')) {
    const target = el.closest<HTMLElement>('button, input, select, textarea, [tabindex]');
    if (target) target.focus();
    else (document.activeElement as HTMLElement | null)?.blur();
  }
  send(PointerEvent, 'pointerup');
  send(MouseEvent, 'mouseup');
  send(MouseEvent, 'click');
}

async function observe(
  adapter: ClickAdapter,
  k: ButtonCase,
  fault: ButtonFault | null
): Promise<Seen[]> {
  let setup = k.setup;
  if (fault === 'cut' || fault === 'mode-kept') setup = 'draft';
  let ready: XlsxEditorInstance | null = null;
  const unmount = await mount(adapter, {
    document: setup === 'fits' ? clickWorkbook() : detailsWorkbook(),
    fonts: FONTS,
    onReady: (e: XlsxEditorInstance) => (ready = e),
  });
  let mounted = true;
  const remove = () => {
    if (mounted) unmount();
    mounted = false;
  };
  let watch: ReturnType<typeof watchDocument> | null = null;
  try {
    const instance = (): XlsxEditorInstance | null => ready;
    for (let i = 0; i < 2000 && instance()?.snapshot().status !== 'ready'; i += 1)
      await Bun.sleep(5);
    const editor = instance();
    if (editor?.snapshot().status !== 'ready') throw new Error('mount');
    await start(editor, setup);
    // The strip that shows now: the steps can remove it.
    const strip = find('.xlsx-status-strip')!;
    const more = strip.querySelector<HTMLElement>(MORE)!;
    const messages = [...strip.querySelectorAll('.xlsx-notice')].filter((el) => el.textContent);
    watch = watchDocument(fault);
    const acts: Partial<Record<Step, () => void>> = {
      button: () => press(more),
      strip: () => press(strip),
      message: () => press(messages[0] as HTMLElement),
      bar: () => find('.xlsx-cell-content')!.focus(),
      'to-button': () => fault !== 'focus-kept' && more.focus(),
      close: () => editor.close(),
      unmount: () => fault !== 'stay' && remove(),
      change: () => messages.forEach((el) => el.removeAttribute('data-short')),
    };
    const out: Seen[] = [];
    for (const step of k.steps) {
      const act = acts[step];
      if (act) act();
      else {
        const init = { key: step.replace('Shift+', ''), shiftKey: step.startsWith('Shift+') };
        document.activeElement!.dispatchEvent(
          new KeyboardEvent('keydown', { ...init, bubbles: true, cancelable: true, composed: true })
        );
      }
      await settle(editor);
      const { selectionRef, editing, editText } = editor.snapshot();
      out.push({
        shown: !more.hidden,
        open: strip.hasAttribute('data-open'),
        expanded: more.getAttribute('aria-expanded') === 'true',
        focus: FOCUS.find(([css]) => document.activeElement?.matches(css))?.[1] ?? 'other',
        cell: selectionRef,
        draft: editing ? editText : null,
        listeners: watch.count(),
      });
    }
    return out;
  } finally {
    remove();
    watch?.restore();
    document.body.replaceChildren();
  }
}

if (import.meta.main) {
  let status = 1;
  try {
    const adapter = ADAPTERS.find((a) => a === process.argv[2]);
    if (!adapter) throw new Error('adapter');
    const rows: [Seen[], Seen[]][] = [];
    for (const k of BUTTON_CASES)
      rows.push([await observe(adapter, k, null), await observe(adapter, k, k.fault)]);
    const line = JSON.stringify({ schema: 1, adapter, rows } satisfies ButtonOutput);
    await new Promise((done) => process.stdout.write(line + '\n', done));
    status = 0;
  } catch {
    console.error('A message details check did not run.');
  }
  // React and Vue can still hold scheduled work for the global DOM.
  process.exit(status);
}
