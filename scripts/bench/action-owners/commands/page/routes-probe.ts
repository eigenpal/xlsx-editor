// The page side of the route cases (`../route-cases.ts`). Each adapter page (`routes-react.ts`,
// `routes-vue.ts`) mounts the real editor root, and with `chrome` one route: the menu bar, the
// grid context menu, or a toolbar with only the slots that the cases press (`ROUTE_SLOTS`). The
// runner (`../browser-checks.ts`) drives the editor instance, the mount and the real keyboard and
// pointer; this probe performs one named step at a time and reads the state.
//
// With `chrome`, the clipboard is this page's own stub, which holds each read until a `clip` step
// settles it, so a case can change the editor while the read waits (`delayed-command.ts`). After
// `hold-writes` it also holds each write, until `end-writes` or `fail-held` settles it. The
// stub replaces the clipboard of this page's window only. The page also records the text that
// each copy or cut event carries after the grid wrote it, and each write of the stub's clipboard
// (the command's own write, `writeClipboard`).
//
// After a `listen` step, the page hears the editor as a host that saves on each edit does: for each
// `change` with no `source`, it saves, and it records each `rejection`. The read opens the last
// saved bytes in a new editor of the page and gives the text of their A1 (`savedContent`).
//
// Every value that crosses to the runner is a plain number, boolean or fixed token.

import { createXlsxEditor, type XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';

/** The route that a case mounts. */
export type RouteChrome = 'menubar' | 'context' | 'toolbar';

/** The slots of a route that a case presses, by slot ID. A toolbar case mounts all of them. */
export const ROUTE_SLOTS = [
  'edit.cut',
  'edit.copy',
  'edit.paste',
  'edit.selectAll',
  'file.open',
  'merge.merge',
  'merge.mergeCenter',
  'merge.unmerge',
  'sheet.add',
  'view.headings',
  'view.zoomIn',
  'view.zoomOut',
  'view.zoomReset',
] as const;

/** A slot of a route that a case presses, such as `edit.paste`. */
export type RouteSlot = (typeof ROUTE_SLOTS)[number];

/** What a page gives its adapter mount. */
export interface RouteMountInput {
  readonly chrome: RouteChrome | null;
  readonly bytes: Uint8Array;
  readonly mode: 'edit' | 'view';
  readonly onChange: () => void;
  readonly onReady: (editor: XlsxEditorInstance) => void;
}

/** What an adapter mount controls. */
export interface RouteMountControl {
  /** Unmount the root: the adapter destroys its editor. */
  unmountRoot(): void;
}

export type RouteMount = (host: HTMLElement, input: RouteMountInput) => RouteMountControl;

export interface RoutePageConfig {
  readonly bytes: readonly number[];
  readonly mode: 'edit' | 'view';
  readonly chrome?: RouteChrome;
}

/** One step of a case. `press`, `compose` and `click` steps run in the runner. */
export type Step =
  | {
      readonly k: 'editor';
      readonly op:
        | 'select'
        | 'home'
        | 'range'
        | 'merge'
        | 'view'
        | 'edit'
        | 'zoom'
        | 'zoomMax'
        | 'zoomMin'
        | 'cancel'
        | 'barSame'
        | 'barCompose'
        | 'barEnd';
    }
  | { readonly k: 'unmount' }
  | { readonly k: 'listen' }
  | { readonly k: 'destroy' }
  | { readonly k: 'reset' }
  | { readonly k: 'focusGrid' }
  /** Scroll the grid down and right, as a wheel does. */
  | { readonly k: 'scroll' }
  | { readonly k: 'press'; readonly key: string }
  | {
      readonly k: 'click';
      readonly target: RouteChrome;
      readonly slot?: RouteSlot;
      /** The generated workbook that Open picks in the file chooser: `second` when absent. */
      readonly pick?: 'second' | 'broken';
    }
  | {
      readonly k: 'clip';
      readonly op:
        'resolve' | 'reject' | 'fail-writes' | 'hold-writes' | 'end-writes' | 'fail-held';
      readonly text?: string;
    }
  | { readonly k: 'sheet'; readonly index: number }
  /** Select the ranges that `ref` names, as the name box does. */
  | { readonly k: 'refer'; readonly ref: string }
  | { readonly k: 'refusal' }
  | { readonly k: 'outside' }
  | { readonly k: 'composing' }
  | { readonly k: 'compose'; readonly op: 'start' | 'commit'; readonly text: string }
  | { readonly k: 'reload' };

/** The clipboard text that a held read gives. */
export const CLIP_TEXT = '7';

export interface RoutesPage {
  mount(config: RoutePageConfig): Promise<boolean>;
  act(step: Step): Promise<string>;
  read(none: null): Promise<Record<string, number | boolean | string | null>>;
}

const frame = (): Promise<void> =>
  new Promise((resolve) => requestAnimationFrame(() => setTimeout(resolve, 0)));

/** The text of A1 of the first sheet of `bytes`, opened in a new editor; null for no bytes. */
async function savedA1(bytes: Uint8Array | null): Promise<string | null> {
  if (!bytes) return null;
  const editor = createXlsxEditor();
  try {
    if ((await editor.load(bytes)).status !== 'ready') return 'not-opened';
    editor.select({ row: 0, col: 0 });
    return editor.snapshot().activeCell?.content ?? null;
  } finally {
    editor.destroy();
  }
}

export function installRoutes(mount: RouteMount): void {
  const host = document.getElementById('editor')!;
  const editors: XlsxEditorInstance[] = [];
  let changes = 0;
  let revision = 0;
  let clipReads = 0;
  let copies = 0;
  let copied: string | null = null;
  let writes = 0;
  let failWrites = false;
  let holdWrites = false;
  let written: string | null = null;
  const held: { resolve: (text: string) => void; reject: (e: Error) => void }[] = [];
  const heldWrites: { end: () => void; fail: () => void }[] = [];
  let prevented: boolean | null = null;
  let lastBytes: readonly number[] = [];
  let control: RouteMountControl | null = null;
  // What a `listen` step heard: the changes of an edit, the state that each read, the closes,
  // the last rejection, and the bytes of the last save.
  let heard = 0;
  let heardStatus: string | null = null;
  let heardContent: string | null = null;
  let closes = 0;
  let rejected: string | null = null;
  let saved: Uint8Array | null = null;

  // The last keydown's default state, after every handler of the page ran.
  host.ownerDocument.addEventListener('keydown', (e) => (prevented = e.defaultPrevented));
  // The text that a copy or a cut event carries after the grid handled it.
  for (const type of ['copy', 'cut'] as const)
    host.ownerDocument.addEventListener(type, (e) => {
      copies += 1;
      copied = e.defaultPrevented ? (e.clipboardData?.getData('text/plain') ?? null) : null;
    });

  const latest = () => editors.at(-1) ?? null;
  const scroller = () => host.querySelector<HTMLElement>('.xlsx-scroller');

  const page: RoutesPage = {
    async mount(config) {
      if (config.chrome) {
        // Before the mount: the Paste route reads whether the window has a clipboard.
        const clipboard = {
          readText: () => {
            clipReads += 1;
            return new Promise<string>((resolve, reject) => held.push({ resolve, reject }));
          },
          // A write ends at once, and the page keeps its text. After `fail-writes`, the browser
          // refuses each write. After `hold-writes`, each write waits for a `clip` step.
          writeText: (text: string) => {
            writes += 1;
            if (failWrites) return Promise.reject(new Error('refused'));
            if (!holdWrites) {
              written = text;
              return Promise.resolve();
            }
            return new Promise<void>((resolve, reject) =>
              heldWrites.push({
                end: () => {
                  written = text;
                  resolve();
                },
                fail: () => reject(new Error('refused')),
              })
            );
          },
        };
        Object.defineProperty(host.ownerDocument.defaultView!.navigator, 'clipboard', {
          configurable: true,
          value: clipboard,
        });
      }
      lastBytes = config.bytes;
      let ready: () => void = () => undefined;
      const done = new Promise<void>((resolve) => (ready = resolve));
      control = mount(host, {
        bytes: new Uint8Array(config.bytes),
        mode: config.mode,
        chrome: config.chrome ?? null,
        onChange: () => void (changes += 1),
        onReady: (editor) => {
          if (!editors.includes(editor)) editors.push(editor);
          ready();
        },
      });
      await done;
      await frame();
      return latest()?.snapshot().status === 'ready';
    },

    async act(step) {
      const editor = latest();
      let out = 'done';
      switch (step.k) {
        case 'editor':
          if (!editor) return 'no-editor';
          if (step.op === 'home') out = String(editor.select({ row: 0, col: 0 }));
          else if (step.op === 'range')
            out = String(editor.select({ row: 0, col: 0 }, { row: 0, col: 1 }));
          else if (step.op === 'merge') out = String(editor.mergeCells().ok);
          else if (step.op === 'view') out = String(editor.setMode('view'));
          else if (step.op === 'edit') out = String(editor.setMode('edit'));
          else if (step.op === 'zoom') editor.setZoom(editor.snapshot().zoom === 1 ? 1.5 : 1);
          else if (step.op === 'zoomMax') editor.setZoom(Number.MAX_SAFE_INTEGER);
          else if (step.op === 'zoomMin') editor.setZoom(0);
          else if (step.op === 'cancel') editor.cancelEdit();
          else if (step.op.startsWith('bar')) {
            // The formula bar of the host gives the edit its own text again: with no composition
            // (`barSame`), or as the start or the end of one (`barCompose`, `barEnd`).
            const text = editor.snapshot().editText ?? '';
            const composing = step.op === 'barSame' ? undefined : step.op === 'barCompose';
            const options = composing === undefined ? undefined : { composing };
            out = String(editor.setEditText(text, options).ok);
          } else out = String(editor.select({ row: 0, col: 1 }));
          break;
        case 'listen':
          if (!editor) return 'no-editor';
          editor.on('change', (change) => {
            if (change.source) {
              closes += 1;
              return;
            }
            heard += 1;
            const s = editor.snapshot();
            heardStatus = s.status;
            heardContent = s.activeCell?.content ?? null;
            saved = editor.save() ?? saved;
          });
          editor.on('rejection', (refusal) => void (rejected = refusal.code));
          break;
        case 'destroy':
          if (!editor) return 'no-editor';
          editor.destroy();
          out = editor.snapshot().status;
          break;
        case 'unmount': {
          const before = editors.length;
          control?.unmountRoot();
          out = String(before);
          break;
        }
        case 'reset':
          changes = 0;
          revision = editor?.snapshot().revision ?? 0;
          prevented = null;
          break;
        case 'focusGrid':
          editor?.focus();
          out = String(!!host.ownerDocument.activeElement?.closest('.xlsx-surface'));
          break;
        case 'scroll': {
          const grid = scroller();
          grid?.scrollTo(600, 600);
          await frame();
          out = String(!!grid && grid.scrollLeft > 0 && grid.scrollTop > 0);
          break;
        }
        case 'press':
        case 'compose':
        case 'click':
          return 'runner';
        case 'clip': {
          if (step.op === 'fail-writes' || step.op === 'hold-writes') {
            if (step.op === 'fail-writes') failWrites = true;
            else holdWrites = true;
            break;
          }
          if (step.op === 'end-writes' || step.op === 'fail-held') {
            const ending = heldWrites.splice(0);
            for (const w of ending) (step.op === 'end-writes' ? w.end : w.fail)();
            out = String(ending.length);
            // The end of a write runs in a later task than the settle.
            await new Promise((resolve) => setTimeout(resolve, 0));
            break;
          }
          const reads = held.splice(0);
          for (const r of reads)
            if (step.op === 'resolve') r.resolve(step.text ?? CLIP_TEXT);
            else r.reject(new Error('refused'));
          out = String(reads.length);
          // The paste runs in a later task than the settle.
          await new Promise((resolve) => setTimeout(resolve, 0));
          break;
        }
        case 'outside': {
          // A button of the page outside the editor takes the keyboard.
          let button = host.ownerDocument.querySelector<HTMLButtonElement>('[data-probe-outside]');
          if (!button) {
            button = host.ownerDocument.createElement('button');
            button.type = 'button';
            button.textContent = 'Outside';
            button.setAttribute('data-probe-outside', '');
            host.ownerDocument.body.append(button);
          }
          button.focus();
          out = String(host.ownerDocument.activeElement === button);
          break;
        }
        case 'composing':
          out = String(editor?.snapshot().composing ?? null);
          break;
        case 'refusal':
          out = editor?.snapshot().refusal?.code ?? 'none';
          break;
        case 'sheet':
          if (!editor) return 'no-editor';
          out = String(editor.setActiveSheet(step.index));
          editor.focus();
          break;
        case 'refer':
          if (!editor) return 'no-editor';
          out = String(editor.selectReference(step.ref).ok);
          break;
        case 'reload':
          if (!editor) return 'no-editor';
          // The same bytes, as a new workbook document: the press was on the one before.
          out = (await editor.load(new Uint8Array(lastBytes))).status;
          break;
      }
      await frame();
      return out;
    },

    async read() {
      await frame();
      await frame();
      const editor = latest();
      const doc = host.ownerDocument;
      const active = doc.activeElement;
      const snapshot = editor?.snapshot() ?? null;
      const grid = scroller();
      return {
        changes,
        editors: editors.length,
        prevented,
        focusInGrid: !!active?.closest('.xlsx-surface'),
        focusOutside: !!active?.hasAttribute('data-probe-outside'),
        cellEditors: doc.querySelectorAll('.xlsx-cell-editor').length,
        editorShown: [...doc.querySelectorAll<HTMLElement>('.xlsx-cell-editor')].some(
          (e) => !e.hidden
        ),
        active: snapshot?.activeCell?.ref ?? null,
        columnsAtStart: grid ? grid.scrollLeft === 0 : null,
        rowsAtStart: grid ? grid.scrollTop === 0 : null,
        atStart: grid ? grid.scrollLeft === 0 && grid.scrollTop === 0 : null,
        editing: snapshot?.editing ?? null,
        editText: snapshot?.editText ?? null,
        content: snapshot?.activeCell?.content ?? null,
        edits: snapshot ? snapshot.revision - revision : null,
        refusal: snapshot?.refusal?.code ?? null,
        clipReads,
        held: held.length,
        heldWrites: heldWrites.length,
        copies,
        copied,
        writes,
        written,
        sheet: snapshot?.activeSheet ?? null,
        sheets: snapshot?.sheets.length ?? null,
        selectionRef: snapshot?.selectionRef ?? null,
        zoom: snapshot?.zoom ?? null,
        headings: snapshot?.headings ?? null,
        status: snapshot?.status ?? null,
        heard,
        heardStatus,
        heardContent,
        closes,
        rejected,
        savedContent: await savedA1(saved),
      };
    },
  };
  (window as unknown as { __routes: RoutesPage }).__routes = page;
}
