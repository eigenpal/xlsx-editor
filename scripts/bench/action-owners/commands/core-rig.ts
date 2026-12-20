// The rig of the core command checks (`core-cases.ts`): a real editor (`createXlsxEditor`) with
// a generated workbook, attached to a host in its own happy-dom window, which the case closes at
// the end. No global DOM is installed. A listener of the editor (`subscribe`) records each
// notice, the way a host or any other listener hears a command. Test-side only.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import {
  createXlsxEditor,
  flushEditor,
} from '../../../../packages/core/src/editor/create-editor.ts';
import type {
  EditorSnapshot,
  XlsxEditorOptions,
} from '../../../../packages/core/src/editor/editor-model.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import { BOOKS, type BookKey, type CaseSpec, type Observation } from './evidence.ts';

/**
 * The packaged substitute font as bytes, so no case fetches a font. The same face as the probe
 * tests (`scripts/bench/action/test-editor.ts`), read here without a DOM library.
 */
let font: Uint8Array | undefined;
export function substituteFont() {
  const pkg = Bun.resolveSync(
    '@docx-editor.dev/fonts/package.json',
    join(import.meta.dir, '../../../../packages/core/src')
  );
  font ??= new Uint8Array(readFileSync(join(dirname(pkg), 'assets/Carlito-Regular.ttf')));
  return [
    { family: 'Carlito', bold: false, italic: false, bytes: font, origin: 'substitute' as const },
  ];
}

/** Makes the editor of a case. Tests give a faulty one; the run uses `createXlsxEditor`. */
export type MakeEditor = (options: XlsxEditorOptions) => XlsxEditorInstance;

export interface CoreCase {
  readonly spec: CaseSpec;
  readonly run: (make: MakeEditor) => Promise<Observation>;
}

export const spec = (
  s: Omit<CaseSpec, 'adapter' | 'books' | 'want'> & {
    readonly books?: CaseSpec['books'];
    readonly want: Observation;
  }
): CaseSpec => ({ adapter: 'core', books: ['first'], ...s, want: { loaded: 'ready', ...s.want } });

type Result = { readonly ok: true } | { readonly ok: false; readonly refusal: { code: string } };
export const code = (r: Result): string => (r.ok ? 'ok' : r.refusal.code);

/** A mounted editor: its window, its host and a way to make a second host in that window. */
export interface Mounted {
  readonly e: XlsxEditorInstance;
  /** The grid's scroller in `host`, which takes the grid keys. */
  scroller(host?: HTMLElement): HTMLElement | null;
  readonly host: HTMLElement;
  newHost(): HTMLElement;
  /** Dispatch a keydown of `key` on `target`, as the browser does. */
  key(target: EventTarget | null, key: string): void;
}

/** An editor attached to a host in its own window, and loaded with `book`. */
export async function withMounted(
  make: MakeEditor,
  book: BookKey,
  body: (m: Mounted) => Observation | Promise<Observation>
): Promise<Observation> {
  const { Window } = await import('happy-dom');
  const win = new Window();
  const doc = win.document as unknown as Document;
  const newHost = () => {
    const host = doc.createElement('div');
    doc.body.append(host);
    return host;
  };
  const scroller = (at: HTMLElement) => at.querySelector<HTMLElement>('.xlsx-scroller');
  const size = (at: HTMLElement) => {
    const s = scroller(at);
    if (!s) return;
    Object.defineProperty(s, 'clientWidth', { get: () => 800 });
    Object.defineProperty(s, 'clientHeight', { get: () => 400 });
  };
  const host = newHost();
  const e = make({ fonts: substituteFont(), translate: (k) => k, mode: 'edit' });
  const KeyboardEvent = win.KeyboardEvent as unknown as typeof globalThis.KeyboardEvent;
  const m: Mounted = {
    e,
    host,
    scroller: (at = host) => scroller(at),
    newHost,
    key: (target, key) =>
      target?.dispatchEvent(new KeyboardEvent('keydown', { key, bubbles: true, cancelable: true })),
  };
  try {
    e.attach(host);
    size(host);
    const loaded = (await e.load(BOOKS[book]())).status;
    flushEditor(e);
    return { loaded, ...(await body(m)) };
  } finally {
    e.destroy();
    await win.happyDOM.close();
  }
}

/**
 * Record each notification while `run` runs: `read` of the snapshot, and whether it came while
 * another notification of this recorder still ran (a nested round). `answer` runs once, inside
 * the first notification, as a listener's own command.
 */
export function heard<T>(
  editor: XlsxEditorInstance,
  read: (s: EditorSnapshot) => T,
  run: () => void,
  answer?: () => void
) {
  const seen: T[] = [];
  let inside = false;
  let nested = false;
  let answered = false;
  const off = editor.subscribe(() => {
    if (inside) nested = true;
    inside = true;
    try {
      seen.push(read(editor.snapshot()));
      if (answer && !answered) {
        answered = true;
        answer();
      }
    } finally {
      inside = false;
    }
  });
  try {
    run();
  } finally {
    off();
  }
  return { seen, nested };
}

/** Whether `bytes` open with `text` in A1 of the first sheet, in a new editor. */
export async function opensWith(make: MakeEditor, bytes: Uint8Array | null, text: string) {
  if (!bytes) return false;
  const editor = make({ fonts: substituteFont(), translate: (k) => k });
  try {
    const s = await editor.load(bytes);
    return (
      s.status === 'ready' &&
      editor.select({ row: 0, col: 0 }) &&
      editor.snapshot().activeCell?.content === text
    );
  } finally {
    editor.destroy();
  }
}

/** The longest time of one core case. */
const CASE_MS = 20_000;

/** Run `cases`. A case that throws or times out observes nothing. */
export async function runCases(
  cases: readonly CoreCase[],
  make: MakeEditor = createXlsxEditor
): Promise<{ spec: CaseSpec; seen: Observation | null }[]> {
  const out: { spec: CaseSpec; seen: Observation | null }[] = [];
  for (const c of cases) {
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      const seen = await Promise.race([
        c.run(make),
        new Promise<null>((resolve) => (timer = setTimeout(() => resolve(null), CASE_MS))),
      ]);
      out.push({ spec: c.spec, seen });
    } catch {
      out.push({ spec: c.spec, seen: null });
    } finally {
      clearTimeout(timer);
    }
  }
  return out;
}
