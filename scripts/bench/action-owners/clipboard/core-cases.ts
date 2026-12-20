// The core checks of `attach` and `setMode` (`cases.ts`): a real editor (`createXlsxEditor`) over
// the generated workbook, attached to hosts in its own happy-dom window, which each check closes
// at the end. No global DOM is installed, so these checks run in the runner's own process on
// every call. A check that throws, times out or misses its setup observes nothing.

import { Window } from 'happy-dom';
import { createXlsxEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/editor-instance.ts';
import type { XlsxEditorOptions } from '../../../../packages/core/src/editor/editor-model.ts';
import type { GridContextMenuRequest } from '../../../../packages/core/src/editor/grid-context-menu.ts';
import { clipboardBook, coreChecks, type ClipboardCheck, type Observation } from './cases.ts';
import {
  cellContent,
  delayedPaste,
  fire,
  flushEditor,
  refusalOf,
  secondaryPress,
  substituteFonts,
} from './rig.ts';

/** Makes the editor of a check. Tests give a faulty one; the run uses `createXlsxEditor`. */
export type MakeEditor = (options: XlsxEditorOptions) => XlsxEditorInstance;

interface Rig {
  readonly e: XlsxEditorInstance;
  readonly win: Window;
  /** A new host in the window, laid out as a grid of 800 by 400. */
  host(): HTMLElement;
  /** Size the scroller that `attach` built in `at`, and paint. */
  size(at: HTMLElement): HTMLElement | null;
}

async function withEditor(
  make: MakeEditor,
  body: (r: Rig) => Promise<Observation | null>
): Promise<Observation | null> {
  const win = new Window();
  const doc = win.document as unknown as Document;
  const e = make({ fonts: substituteFonts(), translate: (k) => k, mode: 'edit' });
  const host = () => {
    const h = doc.createElement('div');
    doc.body.append(h);
    return h;
  };
  const size = (at: HTMLElement) => {
    const s = at.querySelector<HTMLElement>('.xlsx-scroller');
    if (!s) return null;
    Object.defineProperty(s, 'clientWidth', { configurable: true, get: () => 800 });
    Object.defineProperty(s, 'clientHeight', { configurable: true, get: () => 400 });
    flushEditor(e);
    return s;
  };
  try {
    return await body({ e, win, host, size });
  } finally {
    e.destroy();
    await win.happyDOM.close();
  }
}

/** Attach to a new host, load the workbook, and size the grid. */
async function opened(r: Rig): Promise<{ host: HTMLElement; scroller: HTMLElement } | null> {
  const host = r.host();
  r.e.attach(host);
  if ((await r.e.load(clipboardBook())).status !== 'ready') return null;
  const scroller = r.size(host);
  return scroller ? { host, scroller } : null;
}

/** A secondary press on B1 of `host`; `listener` hears the first notice, as host code. */
function pressB1(r: Rig, host: HTMLElement, listener?: () => void) {
  const requests: GridContextMenuRequest[] = [];
  const off = r.e.on('contextMenu', (q) => requests.push(q));
  let heard = false;
  const unsub = listener
    ? r.e.subscribe(() => {
        if (heard) return;
        heard = true;
        listener();
      })
    : () => {};
  const canceled = secondaryPress(host, 0, 1);
  unsub();
  off();
  return { canceled, requests };
}

const ref = (q: GridContextMenuRequest | undefined) =>
  q && q.range.start.row === q.range.end.row && q.range.start.col === q.range.end.col
    ? String.fromCharCode(65 + q.range.start.col) + String(q.range.start.row + 1)
    : null;

type Body = (r: Rig) => Promise<Observation | null>;

const BODIES: Readonly<Record<string, Body>> = {
  'attach.moves-surface': async (r) => {
    const first = await opened(r);
    if (!first) return null;
    const second = r.host();
    r.e.attach(second);
    // A surface that did not move gives its own observation: no grid takes the copy.
    const scroller = r.size(second);
    let f: { taken: boolean; text: string | null } = { taken: false, text: null };
    if (scroller && r.e.select({ row: 0, col: 0 })) {
      scroller.focus();
      f = fire('copy', scroller);
    }
    return {
      firstEmpty: first.host.childElementCount === 0,
      surface: second.querySelector('.xlsx-stage') !== null,
      taken: f.taken,
      text: f.text,
    };
  },
  'attach.press-opens-menu': async (r) => {
    const first = await opened(r);
    if (!first) return null;
    const p = pressB1(r, first.host);
    if (p.canceled === null) return null;
    return { canceled: p.canceled, requests: p.requests.length, range: ref(p.requests[0]) };
  },
  'attach.press-reattached': async (r) => {
    const first = await opened(r);
    if (!first) return null;
    const second = r.host();
    const p = pressB1(r, first.host, () => r.e.attach(second));
    if (p.canceled === null) return null;
    const surface = second.querySelector('.xlsx-stage') !== null;
    return { canceled: p.canceled, requests: p.requests.length, surface };
  },
  'setMode.to-view': async (r) => {
    const first = await opened(r);
    if (!first) return null;
    const changed = r.e.setMode('view');
    const cut = r.e.cut();
    return {
      changed,
      mode: r.e.snapshot().mode,
      readonly: first.scroller.getAttribute('aria-readonly'),
      refusal: cut.ok ? null : cut.refusal.code,
    };
  },
  'setMode.same-mode-keeps-paste': async (r) => {
    const first = await opened(r);
    if (!first || !r.e.select({ row: 0, col: 2 })) return null;
    const paste = delayedPaste(r.e);
    if (!paste.pressed) return null;
    const changed = r.e.setMode('edit');
    await paste.answer('9');
    const refusal = refusalOf(r.e);
    return { changed, refusal, c1: cellContent(r.e, 0, 0, 2) };
  },
  'setMode.round-trip-refuses-paste': async (r) => {
    const first = await opened(r);
    if (!first || !r.e.select({ row: 0, col: 2 })) return null;
    const paste = delayedPaste(r.e);
    if (!paste.pressed) return null;
    const changed = r.e.setMode('view') && r.e.setMode('edit');
    await paste.answer('9');
    const refusal = refusalOf(r.e);
    return { changed, refusal, c1: cellContent(r.e, 0, 0, 2) };
  },
};

/** The longest time of one core check. */
const CHECK_MS = 20_000;

/** Run the core checks. A check that throws or times out observes nothing. */
export async function runCoreChecks(
  make: MakeEditor = createXlsxEditor,
  checks: readonly ClipboardCheck[] = coreChecks()
): Promise<{ check: ClipboardCheck; actual: Observation | undefined }[]> {
  const out: { check: ClipboardCheck; actual: Observation | undefined }[] = [];
  for (const check of checks) {
    const body = BODIES[check.body];
    let timer: ReturnType<typeof setTimeout> | undefined;
    try {
      const seen = body
        ? await Promise.race([
            withEditor(make, body),
            new Promise<null>((resolve) => (timer = setTimeout(() => resolve(null), CHECK_MS))),
          ])
        : null;
      out.push({ check, actual: seen ?? undefined });
    } catch {
      out.push({ check, actual: undefined });
    } finally {
      clearTimeout(timer);
    }
  }
  return out;
}
