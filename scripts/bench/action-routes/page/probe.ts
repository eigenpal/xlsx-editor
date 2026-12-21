// The page side of the route checks (`../run.ts`). Each adapter page mounts the real editor
// component with its toolbar, and installs this probe as `window.__routes`. The runner presses
// the real toolbar slots and keys with browser input; the probe only reads state, counts the
// listener work of each dispatch, makes the setup edits, and installs the deliberate faults of
// the control rows. It never presses a route itself.
//
// Every value that crosses to the runner is a plain number, boolean, token, or byte array.

import type { EditorSnapshot, XlsxEditorInstance } from '@xlsx-editor.dev/core/editor';

/** The adapter ref members that the probe reads (`XlsxEditorRef` of both adapters). */
export interface ProbeRef {
  save(): Uint8Array | null;
  snapshot(): EditorSnapshot;
  getEditor(): XlsxEditorInstance | null;
}

/** What an adapter page gives the probe. */
export interface MountOptions {
  readonly bytes: Uint8Array;
  readonly mode: 'edit' | 'view';
  readonly onSave: (bytes: Uint8Array, revision: number) => void;
}

export type Mount = (
  host: HTMLElement,
  options: MountOptions
) => Promise<{ ref: () => ProbeRef | null }>;

/** The faults of the control rows. Each changes the page, never the editor source. */
export type Fault = 'duplicate-consumer' | 'absent-consumer' | 'hidden-consumer' | 'wrong-outcome';

/** The state that the runner reads around a dispatch. */
export interface StateView {
  readonly status: string;
  readonly revision: number;
  readonly canUndo: boolean;
  readonly canRedo: boolean;
  readonly mode: 'edit' | 'view';
  readonly protectedSheet: boolean;
  readonly refusal: string | null;
  /** Whether a cell editor is open: the input began an edit instead of running a command. */
  readonly editing: boolean;
  readonly gridFocused: boolean;
  /** The active cell reference of the generated sheet, for example `A1`. */
  readonly active: string | null;
}

/** The listener work since the last `resetWork`. */
export interface WorkView {
  readonly subscribeCalls: number;
  readonly changeEvents: number;
  readonly selectionEvents: number;
  readonly rejectionEvents: number;
  readonly saveCallbacks: number;
}

/** The IDs of the setup edits. Each uses the instance API, so it is no route under test. */
export type Setup = 'bold-a1' | 'value-b1';

/** A cell of the generated sheet: its reference and its 0-based row and column. */
export interface CellPoint {
  readonly ref: 'A1' | 'B1';
  readonly row: number;
  readonly col: number;
}

/**
 * One setup edit, as one plain object (`../inputs.ts`, `SETUP_EDITS`): toggle bold on `target`,
 * or enter `value` in `target`, then select `returnTo`. The probe performs exactly this object
 * and holds no setup value of its own.
 */
export interface SetupEdit {
  readonly id: Setup;
  readonly kind: 'toggle-bold' | 'enter-value';
  readonly target: CellPoint;
  /** The text that an `enter-value` edit commits; null for `toggle-bold`. */
  readonly value: string | null;
  readonly returnTo: CellPoint;
}

export interface RoutesPage {
  open(config: { bytes: number[]; mode: 'edit' | 'view' }): Promise<StateView>;
  state(): StateView;
  /**
   * The ref's save, as evidence: the bytes and the revision after the save. A save commits an
   * open cell edit first, so a later revision than before the call shows that commit.
   */
  save(): { bytes: number[]; revision: number } | null;
  /** The bytes of the last `onSave` delivery, with its revision, and the delivery count. */
  delivered(): { bytes: number[] | null; revision: number; count: number };
  setup(edit: SetupEdit): { ok: boolean; refusal: string | null };
  /** A history step through the instance API, for the setup of a redo check. */
  step(kind: 'undo' | 'redo'): { ok: boolean; refusal: string | null };
  setMode(mode: 'edit' | 'view'): boolean;
  select(row: number, col: number): boolean;
  focusGrid(): boolean;
  resetWork(): void;
  work(): WorkView;
  inject(fault: Fault): void;
}

const SLOT_BOLD = '[data-slot="font.bold"]';

export function installRoutes(mount: Mount): void {
  const host = document.getElementById('editor');
  if (!host) throw new Error('route page: no editor host');
  let ref: () => ProbeRef | null = () => null;
  const counts = {
    subscribeCalls: 0,
    changeEvents: 0,
    selectionEvents: 0,
    rejectionEvents: 0,
    saveCallbacks: 0,
  };
  let lastSaved: { bytes: Uint8Array; revision: number } | null = null;
  let saveCount = 0;

  const editor = (): XlsxEditorInstance => {
    const e = ref()?.getEditor();
    if (!e) throw new Error('route page: no editor');
    return e;
  };

  const state = (): StateView => {
    const s = editor().snapshot();
    const active = document.activeElement;
    return {
      status: s.status,
      revision: s.revision,
      canUndo: s.canUndo,
      canRedo: s.canRedo,
      mode: s.mode,
      protectedSheet: s.protection !== null,
      refusal: s.refusal?.code ?? null,
      editing: s.editing,
      gridFocused: !!active && !!active.closest('.xlsx-scroller'),
      active: s.activeCell?.ref ?? null,
    };
  };

  const waitReady = async (): Promise<void> => {
    for (let i = 0; i < 600; i += 1) {
      const e = ref()?.getEditor();
      if (e && e.snapshot().status === 'ready') return;
      if (e && e.snapshot().status === 'failed') throw new Error('route page: open failed');
      await new Promise((r) => setTimeout(r, 25));
    }
    throw new Error('route page: the editor did not become ready');
  };

  const page: RoutesPage = {
    async open({ bytes, mode }) {
      const mounted = await mount(host, {
        bytes: new Uint8Array(bytes),
        mode,
        onSave: (saved, revision) => {
          counts.saveCallbacks += 1;
          saveCount += 1;
          lastSaved = { bytes: saved, revision };
        },
      });
      ref = mounted.ref;
      await waitReady();
      const e = editor();
      e.subscribe(() => {
        counts.subscribeCalls += 1;
      });
      e.on('change', () => {
        counts.changeEvents += 1;
      });
      e.on('selectionChange', () => {
        counts.selectionEvents += 1;
      });
      e.on('rejection', () => {
        counts.rejectionEvents += 1;
      });
      await document.fonts.ready;
      return state();
    },
    state,
    save() {
      const r = ref();
      if (!r) return null;
      const bytes = r.save();
      return bytes ? { bytes: Array.from(bytes), revision: r.snapshot().revision } : null;
    },
    delivered() {
      return {
        bytes: lastSaved ? Array.from(lastSaved.bytes) : null,
        revision: lastSaved?.revision ?? -1,
        count: saveCount,
      };
    },
    setup(edit) {
      const e = editor();
      e.select({ row: edit.target.row, col: edit.target.col });
      let r: ReturnType<XlsxEditorInstance['commitEdit']>;
      if (edit.kind === 'toggle-bold') r = e.toggleFormat('bold');
      else {
        if (edit.value === null) return { ok: false, refusal: 'no-setup-value' };
        const begun = e.beginEdit(edit.value, 'enter');
        if (!begun.ok) return { ok: false, refusal: begun.refusal.code };
        r = e.commitEdit();
      }
      e.select({ row: edit.returnTo.row, col: edit.returnTo.col });
      return { ok: r.ok, refusal: r.ok ? null : r.refusal.code };
    },
    step(kind) {
      const r = kind === 'undo' ? editor().undo() : editor().redo();
      return { ok: r.ok, refusal: r.ok ? null : r.refusal.code };
    },
    setMode: (mode) => editor().setMode(mode),
    select: (row, col) => editor().select({ row, col }),
    focusGrid() {
      editor().focus();
      return state().gridFocused;
    },
    resetWork() {
      for (const key of Object.keys(counts) as (keyof typeof counts)[]) counts[key] = 0;
    },
    work: () => ({ ...counts }),
    inject(fault) {
      const win = host.ownerDocument.defaultView!;
      const isBoldChord = (e: KeyboardEvent): boolean =>
        (e.ctrlKey || e.metaKey) && !e.altKey && !e.shiftKey && e.key.toLowerCase() === 'b';
      if (fault === 'duplicate-consumer') {
        // A second consumer of the same chord: it toggles bold as well, and lets the event go on.
        win.addEventListener(
          'keydown',
          (e) => {
            if (isBoldChord(e)) editor().toggleFormat('bold');
          },
          true
        );
      } else if (fault === 'wrong-outcome') {
        // The chord reaches a consumer that runs the wrong command.
        win.addEventListener(
          'keydown',
          (e) => {
            if (!isBoldChord(e)) return;
            e.preventDefault();
            e.stopImmediatePropagation();
            editor().toggleFormat('italic');
          },
          true
        );
      } else if (fault === 'absent-consumer') {
        // The slot renders, but its press reaches no handler.
        win.addEventListener(
          'click',
          (e) => {
            if ((e.target as Element | null)?.closest?.(SLOT_BOLD)) e.stopImmediatePropagation();
          },
          true
        );
      } else {
        // The slot stays in the document, and no user can see it.
        const style = host.ownerDocument.createElement('style');
        style.textContent = `${SLOT_BOLD}{visibility:hidden}`;
        host.ownerDocument.head.append(style);
      }
    },
  };
  (window as unknown as { __routes: RoutesPage }).__routes = page;
}
