// The executed checks of the editor sites that the pivot table work changed: the store
// subscription of `Editor.loadBytes`, which now keeps the opened facts of the pivot table notice,
// and the `save` route, which now writes the save copy of the store. Each case mounts a real
// editor (`createXlsxEditor`) on a node of a `happy-dom` window of this process, with an open
// font, and destroys the editor and closes the window at the end.
//
// The subscription is observed through a spy on `WorkbookDocumentStore.prototype.subscribe`,
// installed for one case and restored after it: it counts each subscription of each store until
// its unsubscribe runs. A state of the lifecycle is the state of the store subscription:
// `active` (the shown store), `inactive` (a store that another load replaced), `reopened` (a new
// store of the same bytes after another load), and `disposed` (after `destroy`).
//
// The notice of the shown sheet `Data` after a source edit names `Sales`, the first of the two
// reports whose certain cache reads `Data!A1:C4`. The saved bytes are read again with no opened
// package: `@invalid="1"` on the shared cache (ECMA-376 Part 1, 18.10.1.67) makes both reports
// stale.

import { readFileSync } from 'node:fs';
import { dirname, join } from 'node:path';
import { Window } from 'happy-dom';
import { editingOf } from '../../../../packages/core/src/editor/cell-editing.ts';
import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { PivotNotice } from '../../../../packages/core/src/editor/pivot-feedback.ts';
import type { XlsxEditorInstance } from '../../../../packages/core/src/editor/xlsx-editor.ts';
import type { FontSource } from '../../../../packages/core/src/layout/index.ts';
import { pivotTablePreview } from '../../../../packages/core/src/store/pivot/pivot-preview.ts';
import { WorkbookDocumentStore } from '../../../../packages/core/src/store/store/document-store.ts';
import type { WorkbookOp } from '../../../../packages/core/src/store/store/ops.ts';
import { BASE_ROWS, cellsBook, wrappedWorked } from './books.ts';
import { num, WORKED, type SourceRuntime } from './cases.ts';
import type { Call, OwnerCase } from './engine.ts';
import { LOAD_SUBSCRIBE, SAVE_ROUTE } from './sites.ts';

type Case = OwnerCase<SourceRuntime>;

let fontCache: FontSource[] | undefined;

/** The core package, which depends on the font package of the editor tests. */
const CORE_DIR = join(import.meta.dir, '../../../../packages/core');

/** The open substitute font of the editor tests (`@docx-editor.dev/fonts`), read once. */
function fonts(): FontSource[] {
  const dir = join(
    dirname(Bun.resolveSync('@docx-editor.dev/fonts/package.json', CORE_DIR)),
    'assets'
  );
  return (fontCache ??= [
    {
      family: 'Carlito',
      bold: false,
      italic: false,
      bytes: new Uint8Array(readFileSync(join(dir, 'Carlito-Regular.ttf'))),
      origin: 'substitute',
    },
  ]);
}

/** The live subscriptions of each store, and all subscriptions, while the spy is installed. */
export interface SubscribeSpy {
  live(store: object | null | undefined): number;
  readonly subscribes: number;
  restore(): void;
}

let spyActive = false;

/**
 * Wraps `WorkbookDocumentStore.prototype.subscribe` for one case. `leak` is a harness fault for
 * the tests: the unsubscribe that the spy returns does nothing.
 */
export function installSubscribeSpy(leak = false): SubscribeSpy {
  if (spyActive) throw new Error('a subscribe spy is installed already');
  spyActive = true;
  const proto = WorkbookDocumentStore.prototype;
  const original = proto.subscribe;
  const live = new WeakMap<object, number>();
  let subscribes = 0;
  const add = (s: object, n: number) => live.set(s, (live.get(s) ?? 0) + n);
  proto.subscribe = function (this: WorkbookDocumentStore, listener) {
    const off = original.call(this, listener);
    subscribes += 1;
    add(this, 1);
    let done = false;
    return () => {
      if (done || leak) return;
      done = true;
      add(this, -1);
      off();
    };
  };
  return {
    live: (s) => (s ? (live.get(s) ?? 0) : 0),
    get subscribes() {
      return subscribes;
    },
    restore() {
      proto.subscribe = original;
      spyActive = false;
    },
  };
}

/** The spy fault of the next cases, for the tests only. */
let leakFault = false;
export function setSubscribeLeakFault(leak: boolean): void {
  leakFault = leak;
}

const noticeFacts = (n: PivotNotice | null) =>
  n ? [n.kind, n.name, n.sheet, n.count, n.reason, n.otherStale] : null;

/** The shown store of an editor. */
export const shownStore = (editor: XlsxEditorInstance) => editingOf(editor)?.target?.store ?? null;

export interface Mounted {
  readonly editor: XlsxEditorInstance;
  readonly spy: SubscribeSpy;
  /** The calls of the editor listener so far. */
  notes(): number;
  destroy(): void;
}

/** Mounts an editor with a subscribe spy, runs `body`, and releases everything. */
export async function withEditor<T>(
  rt: SourceRuntime,
  body: (m: Mounted) => Promise<T>
): Promise<T> {
  const faces = fonts();
  const spy = installSubscribeSpy(leakFault);
  const win = new Window();
  let destroyed = false;
  let notes = 0;
  let editor: XlsxEditorInstance;
  try {
    editor = rt.createXlsxEditor({ fonts: faces });
  } catch (e) {
    spy.restore();
    await win.happyDOM.close();
    throw e;
  }
  const destroy = () => {
    if (destroyed) return;
    destroyed = true;
    editor.destroy();
  };
  try {
    const doc = win.document as unknown as Document;
    const host = doc.createElement('div');
    doc.body.appendChild(host);
    editor.attach(host);
    editor.subscribe(() => (notes += 1));
    return await body({ editor, spy, notes: () => notes, destroy });
  } finally {
    destroy();
    spy.restore();
    await win.happyDOM.close();
  }
}

/** Loads `bytes` and waits for the editor to settle. */
async function load(m: Mounted, bytes: Uint8Array, call: Call) {
  const snapshot = await call('load', (b: Uint8Array) => m.editor.load(b))(bytes);
  flushEditor(m.editor);
  return snapshot.status;
}

/** A direct store edit, as another writer of the store makes it. */
function edit(store: WorkbookDocumentStore | null, ops: readonly WorkbookOp[], call: Call) {
  if (!store) return false;
  const r = call('transact', (o: readonly WorkbookOp[]) => store.transact(o, { origin: 'system' }))(
    ops
  );
  return r.ok;
}

const SOURCE_EDIT = [num('Data', 'C2', 25)];
/** The notice of the shown sheet `Data` after the source edit. */
const STALE_NOTICE = ['stale', 'Sales', 'Report', 2, 'source-edited', 0];
const PLAIN = () => cellsBook(BASE_ROWS);

/** The states of the reports of saved bytes, read with no opened package. */
export function reopened(rt: SourceRuntime, bytes: Uint8Array | null) {
  if (!bytes) return null;
  const read = rt.readXlsx(bytes);
  if (!read.ok) return 'unreadable';
  return pivotTablePreview(read.pkg).tables.map((t) => [t.name, t.state, t.stale]);
}

export const BOTH_STALE = [
  ['Sales', 'stale', ['cache-invalid']],
  ['Filtered', 'stale', ['cache-invalid']],
];
export const BOTH_UNVERIFIED = [
  ['Sales', 'unverified', []],
  ['Filtered', 'unverified', []],
];

/** Every editor case. */
export const EDITOR_CASES: readonly Case[] = [
  {
    // The shown store has one live subscription. A source edit through the store reaches the
    // editor: a note, the new revision, and the stale notice of the shown sheet.
    check: 'reports.editor.subscribe-active',
    ids: [LOAD_SUBSCRIBE],
    state: 'active',
    books: [WORKED],
    expected: {
      result: {
        status: 'ready',
        live: 1,
        subscribes: 1,
        before: null,
        edited: true,
        noted: true,
        revision: 1,
        after: STALE_NOTICE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const status = await load(m, bytes!, call);
        const store = shownStore(m.editor);
        const before = noticeFacts(m.editor.snapshot().pivotNotice);
        const n = m.notes();
        const edited = edit(store, SOURCE_EDIT, call);
        flushEditor(m.editor);
        const after = m.editor.snapshot();
        return {
          status,
          live: m.spy.live(store),
          subscribes: m.spy.subscribes,
          before,
          edited,
          noted: m.notes() > n,
          revision: after.revision,
          after: noticeFacts(after.pivotNotice),
        };
      }),
  },
  {
    // The shown sheet `Report` of a workbook whose `Sales` grand total is inside
    // `mc:AlternateContent`: the notice says that `Sales` is unavailable. A source edit through
    // the store reaches the editor: `Filtered` is now stale and comes first, and `Sales` stays
    // unavailable, so the stale count is 1, never stored or current.
    check: 'reports.editor.wrapped-active',
    ids: [LOAD_SUBSCRIBE],
    state: 'active',
    books: [wrappedWorked],
    expected: {
      result: {
        status: 'ready',
        shown: true,
        live: 1,
        before: ['unavailable', 'Sales', 'Report', 1, null, 0],
        edited: true,
        noted: true,
        after: ['stale', 'Filtered', 'Report', 1, 'source-edited', 0],
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const status = await load(m, bytes!, call);
        const shown = m.editor.setActiveSheet(1);
        flushEditor(m.editor);
        const store = shownStore(m.editor);
        const before = noticeFacts(m.editor.snapshot().pivotNotice);
        const n = m.notes();
        const edited = edit(store, SOURCE_EDIT, call);
        flushEditor(m.editor);
        return {
          status,
          shown,
          live: m.spy.live(store),
          before,
          edited,
          noted: m.notes() > n,
          after: noticeFacts(m.editor.snapshot().pivotNotice),
        };
      }),
  },
  {
    // Another load replaces the store: the old one has no live subscription, and an edit of it
    // does not reach the editor, which shows the new workbook at revision 0 with no notice.
    check: 'reports.editor.subscribe-inactive',
    ids: [LOAD_SUBSCRIBE],
    state: 'inactive',
    books: [WORKED, PLAIN()],
    expected: {
      result: {
        old: 0,
        shown: 1,
        subscribes: 2,
        edited: true,
        noted: false,
        revision: 0,
        notice: null,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [a, b]) =>
      withEditor(rt, async (m) => {
        await load(m, a!, call);
        const old = shownStore(m.editor);
        await load(m, b!, call);
        const shown = shownStore(m.editor);
        const n = m.notes();
        const edited = edit(old, SOURCE_EDIT, call);
        flushEditor(m.editor);
        const after = m.editor.snapshot();
        return {
          old: m.spy.live(old),
          shown: m.spy.live(shown),
          subscribes: m.spy.subscribes,
          edited,
          noted: m.notes() > n,
          revision: after.revision,
          notice: noticeFacts(after.pivotNotice),
        };
      }),
  },
  {
    // The same bytes again after another load: a new store with one live subscription, none on
    // the two stores before it, and a source edit of the new store reaches the editor.
    check: 'reports.editor.subscribe-reopened',
    ids: [LOAD_SUBSCRIBE],
    state: 'reopened',
    books: [WORKED, PLAIN()],
    expected: {
      result: {
        live: 1,
        old: 0,
        distinct: true,
        subscribes: 3,
        edited: true,
        noted: true,
        after: STALE_NOTICE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [a, b]) =>
      withEditor(rt, async (m) => {
        await load(m, a!, call);
        const first = shownStore(m.editor);
        await load(m, b!, call);
        const second = shownStore(m.editor);
        await load(m, a!, call);
        const store = shownStore(m.editor);
        const n = m.notes();
        const edited = edit(store, SOURCE_EDIT, call);
        flushEditor(m.editor);
        return {
          live: m.spy.live(store),
          old: m.spy.live(first) + m.spy.live(second),
          distinct: store !== first,
          subscribes: m.spy.subscribes,
          edited,
          noted: m.notes() > n,
          after: noticeFacts(m.editor.snapshot().pivotNotice),
        };
      }),
  },
  {
    // After `destroy`, the store has no live subscription, and an edit of it reaches nothing.
    check: 'reports.editor.subscribe-disposed',
    ids: [LOAD_SUBSCRIBE],
    state: 'disposed',
    books: [WORKED],
    expected: {
      result: { before: 1, live: 0, subscribes: 1, edited: true, noted: false },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        await load(m, bytes!, call);
        const store = shownStore(m.editor);
        const before = m.spy.live(store);
        call('destroy', () => m.destroy())();
        const n = m.notes();
        const edited = edit(store, SOURCE_EDIT, call);
        return {
          before,
          live: m.spy.live(store),
          subscribes: m.spy.subscribes,
          edited,
          noted: m.notes() > n,
        };
      }),
  },
  {
    // A typed source edit (`Data!C2`, row 1, column 2), then `save()`: the notice of `Data` is
    // stale, and both reports of the saved bytes are stale through `@invalid`.
    check: 'reports.editor.save-edited',
    ids: [SAVE_ROUTE],
    state: 'editable',
    books: [WORKED],
    expected: { result: { entered: true, notice: STALE_NOTICE, saved: BOTH_STALE }, work: {} },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        await load(m, bytes!, call);
        const entered = m.editor.enterValue('25', { row: 1, col: 2 }).ok;
        flushEditor(m.editor);
        const notice = noticeFacts(m.editor.snapshot().pivotNotice);
        const saved = call('save', () => m.editor.save())();
        return { entered, notice, saved: reopened(rt, saved) };
      }),
  },
  {
    // `save()` with no edit writes the opened content: no flag, both reports unverified.
    check: 'reports.editor.save-unedited',
    ids: [SAVE_ROUTE],
    state: 'editable',
    books: [WORKED],
    expected: { result: { notice: null, saved: BOTH_UNVERIFIED }, work: {} },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        await load(m, bytes!, call);
        const notice = noticeFacts(m.editor.snapshot().pivotNotice);
        const saved = call('save', () => m.editor.save())();
        return { notice, saved: reopened(rt, saved) };
      }),
  },
  {
    // An edit and its undo restore the source cells of one known range: no notice, and the save
    // writes no flag.
    check: 'reports.editor.save-undo',
    ids: [SAVE_ROUTE],
    state: 'editable',
    books: [WORKED],
    expected: {
      result: { entered: true, undone: true, notice: null, saved: BOTH_UNVERIFIED },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        await load(m, bytes!, call);
        const entered = m.editor.enterValue('25', { row: 1, col: 2 }).ok;
        const undone = m.editor.undo().ok;
        flushEditor(m.editor);
        const notice = noticeFacts(m.editor.snapshot().pivotNotice);
        const saved = call('save', () => m.editor.save())();
        return { entered, undone, notice, saved: reopened(rt, saved) };
      }),
  },
];
