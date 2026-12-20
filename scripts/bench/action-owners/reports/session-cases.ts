// The executed checks of the two callers that write the save copy of a store outside the editor
// save: the save source of a file session (`createWorkbookFileSession`), which captures the bytes
// of a manual save, of an autosave and of a recovery copy, and `workbookFromTemplate`, which
// writes the new workbook after its template resets.
//
// ECMA-376 Part 1, 18.10.1.67: `x:pivotCacheDefinition/@invalid` (`CT_PivotCacheDefinition`)
// states that a cache needs a refresh. An edit or a reset of a source cell of the worked case
// (`Data!A1:C4`) must give bytes whose two reports reopen as stale (`cache-invalid`); an edit or
// a reset outside the source must not.
//
// Each session case mounts a real editor (`withEditor`), with the subscribe spy of the editor
// cases, so the live subscriptions of a store are counted. A store that a session binds has two:
// the load of the editor and the save source of the session. The destination and the schedule
// of autosave are in memory here, and the recovery store is `memoryRecoveryStore`. The schedule
// runs nothing by itself: a case runs the armed autosave once.

import { flushEditor } from '../../../../packages/core/src/editor/create-editor.ts';
import type { WorkbookFileSession } from '../../../../packages/core/src/editor/file-session.ts';
import { pivotTablePreview } from '../../../../packages/core/src/store/pivot/pivot-preview.ts';
import {
  memoryRecoveryStore,
  type DestinationWrite,
  type RecoveryStore,
  type WorkbookDestination,
} from '../../../../packages/core/src/store/file/save-session.ts';
import { BASE_ROWS, cellsBook, workedTemplate } from './books.ts';
import { num, WORKED, type SourceRuntime } from './cases.ts';
import {
  BOTH_STALE,
  BOTH_UNVERIFIED,
  reopened,
  shownStore,
  withEditor,
  type Mounted,
} from './editor-cases.ts';
import type { Call, OwnerCase } from './engine.ts';
import { SESSION_SOURCE, TEMPLATE_BOOK, TEMPLATE_RESETS_BOOK, TEMPLATE_SHEET } from './sites.ts';

type Case = OwnerCase<SourceRuntime>;

// ---------------------------------------------------------------- harness

/** A destination in memory: version `v<n>` after `n` writes, `null` while it holds no bytes. */
function memoryDestination(initial: Uint8Array | null) {
  let version = initial ? 1 : 0;
  let held = initial;
  const d = {
    writes: 0,
    get bytes() {
      return held;
    },
    destination: {
      version: async () => (held ? `v${version}` : null),
      write: async (bytes: Uint8Array, expected: string | null): Promise<DestinationWrite> => {
        if ((held ? `v${version}` : null) !== expected) return { ok: false, reason: 'conflict' };
        d.writes += 1;
        held = bytes.slice();
        version += 1;
        return { ok: true, version: `v${version}` };
      },
    } satisfies WorkbookDestination,
  };
  return d;
}

/** An autosave schedule that runs nothing by itself: it counts arms and keeps the last run. */
function heldSchedule() {
  const rec = {
    arms: 0,
    last: null as (() => void) | null,
    schedule(run: () => void): () => void {
      rec.arms += 1;
      rec.last = run;
      return () => {};
    },
  };
  return rec;
}

/** Waits for `done`, at most 200 turns of the event loop: a slow save fails, never hangs. */
async function until(done: () => boolean | Promise<boolean>): Promise<boolean> {
  for (let i = 0; i < 200; i += 1) {
    if (await done()) return true;
    await new Promise((r) => setTimeout(r, 1));
  }
  return false;
}

interface Session {
  readonly session: WorkbookFileSession;
  readonly dest: ReturnType<typeof memoryDestination>;
  readonly schedule: ReturnType<typeof heldSchedule>;
  readonly recovery: RecoveryStore;
}

/**
 * A file session of `m.editor` with the autosave `mode`, or none, that opens `bytes` with the
 * version `v1` of a destination that holds them. The options hold functions, so the transcript
 * names them by the constant `label`.
 */
async function openSession(
  m: Mounted,
  bytes: Uint8Array,
  mode: 'none' | 'destination' | 'recovery',
  call: Call,
  rt: SourceRuntime
): Promise<Session & { readonly opened: boolean }> {
  const dest = memoryDestination(bytes);
  const schedule = heldSchedule();
  const recovery = memoryRecoveryStore();
  const options =
    mode === 'none'
      ? {}
      : {
          recovery: { store: recovery, maxCopies: 4, maxBytes: 1 << 24 },
          autosave: { mode, delayMs: 1000, schedule: schedule.schedule },
        };
  const session = call('createWorkbookFileSession', (_label: string) =>
    rt.createWorkbookFileSession(m.editor, options)
  )(`autosave ${mode}`);
  const opened = await call('open', (b: Uint8Array, _target: string) =>
    session.open(b, { destination: dest.destination, version: 'v1' })
  )(bytes, 'held v1');
  flushEditor(m.editor);
  return { session, dest, schedule, recovery, opened: opened.ok };
}

/** The fields of a save result that the sites decide. */
const saveFacts = (r: Awaited<ReturnType<WorkbookFileSession['save']>>) =>
  r.ok ? { ok: true, revision: r.revision, version: r.version } : { ok: false, code: r.code };

/** A typed edit of the source cell `Data!C2` (row 1, column 2) of the shown sheet `Data`. */
const editSource = (m: Mounted) => m.editor.enterValue('25', { row: 1, col: 2 }).ok;
/** A typed edit of `Data!E9`, outside the source and the output. */
const editOutside = (m: Mounted) => m.editor.enterValue('1', { row: 8, col: 4 }).ok;

/** The states of the reports of the store that the editor shows, as the preview gives them. */
const shownReports = (m: Mounted) => {
  const store = shownStore(m.editor);
  return store
    ? pivotTablePreview(store.package).tables.map((t) => [t.name, t.state, t.stale])
    : null;
};

const SAVED_V2 = { ok: true, revision: 1, version: 'v2' };
const CLOSED = { ok: false, code: 'session-closed' };

// ---------------------------------------------------------------- the save source of a session

const SESSION_CASES: readonly Case[] = [
  {
    // A manual save after a source edit: the bound store has 2 live subscriptions, the save
    // writes revision 1 as version `v2`, and both reports of the written bytes are stale.
    check: 'reports.session.manual-source',
    ids: [SESSION_SOURCE],
    books: [WORKED],
    expected: {
      result: {
        opened: true,
        live: 2,
        edited: true,
        saved: SAVED_V2,
        writes: 1,
        written: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'none', call, rt);
        const live = m.spy.live(shownStore(m.editor));
        const edited = editSource(m);
        const saved = saveFacts(await call('save', () => s.session.save())());
        s.session.close();
        return {
          opened: s.opened,
          live,
          edited,
          saved,
          writes: s.dest.writes,
          written: reopened(rt, s.dest.bytes),
        };
      }),
  },
  {
    // The control: an edit outside the source. The save writes, and flags no cache.
    check: 'reports.session.manual-outside',
    ids: [SESSION_SOURCE],
    books: [WORKED],
    expected: {
      result: { opened: true, edited: true, saved: SAVED_V2, written: BOTH_UNVERIFIED },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'none', call, rt);
        const edited = editOutside(m);
        const saved = saveFacts(await call('save', () => s.session.save())());
        s.session.close();
        return { opened: s.opened, edited, saved, written: reopened(rt, s.dest.bytes) };
      }),
  },
  {
    // Autosave to the destination: the source edit arms it, and its one run writes the save
    // copy of revision 1, whose reports are stale. The session counts revision 1 as saved.
    check: 'reports.session.autosave-destination',
    ids: [SESSION_SOURCE],
    books: [WORKED],
    expected: {
      result: {
        opened: true,
        edited: true,
        armed: true,
        written: true,
        writes: 1,
        savedRevision: 1,
        reports: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'destination', call, rt);
        const edited = editSource(m);
        const armed = s.schedule.arms > 0 && s.schedule.last !== null;
        call('autosave', () => s.schedule.last?.())();
        const written = await until(() => s.dest.writes > 0);
        const savedRevision = s.session.state().save?.savedRevision ?? null;
        s.session.close();
        return {
          opened: s.opened,
          edited,
          armed,
          written,
          writes: s.dest.writes,
          savedRevision,
          reports: reopened(rt, s.dest.bytes),
        };
      }),
  },
  {
    // Autosave to recovery copies only: its one run keeps 1 copy and writes nothing to the
    // destination. The copy holds the save copy, so its reports are stale. A restore of the copy
    // to an empty destination shows them stale, and its first save writes them stale again.
    check: 'reports.session.recovery-restore',
    ids: [SESSION_SOURCE],
    books: [WORKED],
    expected: {
      result: {
        opened: true,
        edited: true,
        copies: 1,
        writes: 0,
        copy: BOTH_STALE,
        restored: true,
        shown: BOTH_STALE,
        saved: { ok: true, revision: 0, version: 'v1' },
        written: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'recovery', call, rt);
        const edited = editSource(m);
        call('autosave', () => s.schedule.last?.())();
        await until(async () => (await s.session.recoveries()).length > 0);
        const copies = await s.session.recoveries();
        const kept = copies[0] ? await s.recovery.get(copies[0]) : null;
        const empty = memoryDestination(null);
        const restored = copies[0]
          ? await call('restoreRecovery', (_copy: string) =>
              s.session.restoreRecovery(copies[0]!, { destination: empty.destination })
            )('the first copy')
          : null;
        flushEditor(m.editor);
        const shown = shownReports(m);
        const saved = saveFacts(await call('save', () => s.session.save())());
        s.session.close();
        return {
          opened: s.opened,
          edited,
          copies: copies.length,
          writes: s.dest.writes,
          copy: reopened(rt, kept),
          restored: restored?.ok ?? false,
          shown,
          saved,
          written: reopened(rt, empty.bytes),
        };
      }),
  },
  {
    // Another load of the editor ends the binding: the old store has no live subscription, an
    // edit of it arms no autosave, and a save is refused with no write.
    check: 'reports.session.inactive',
    ids: [SESSION_SOURCE],
    state: 'inactive',
    books: [WORKED, cellsBook(BASE_ROWS)],
    expected: {
      result: {
        opened: true,
        detached: true,
        live: 0,
        edited: true,
        arms: 0,
        saved: CLOSED,
        writes: 0,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes, other]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'destination', call, rt);
        const old = shownStore(m.editor);
        await call('load', (b: Uint8Array) => m.editor.load(b))(other!);
        flushEditor(m.editor);
        const arms = s.schedule.arms;
        const edited = old?.transact([num('Data', 'C2', 25)], { origin: 'system' }).ok ?? false;
        const saved = saveFacts(await call('save', () => s.session.save())());
        s.session.close();
        return {
          opened: s.opened,
          detached: s.session.state().detached,
          live: m.spy.live(old),
          edited,
          arms: s.schedule.arms - arms,
          saved,
          writes: s.dest.writes,
        };
      }),
  },
  {
    // A second open of the same bytes binds a new store: the old one has no live subscription,
    // the new one has 2, and a source edit of the new one saves stale reports.
    check: 'reports.session.reopened',
    ids: [SESSION_SOURCE],
    state: 'reopened',
    books: [WORKED],
    expected: {
      result: {
        opened: true,
        distinct: true,
        old: 0,
        live: 2,
        edited: true,
        saved: SAVED_V2,
        written: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const first = await openSession(m, bytes!, 'none', call, rt);
        const old = shownStore(m.editor);
        const dest = memoryDestination(bytes!);
        const again = await call('open', (b: Uint8Array, _target: string) =>
          first.session.open(b, { destination: dest.destination, version: 'v1' })
        )(bytes!, 'second held v1');
        flushEditor(m.editor);
        const now = shownStore(m.editor);
        // Both counts are read while the session binds `now`, before the edit and the close.
        const live = { old: m.spy.live(old), now: m.spy.live(now) };
        const edited = editSource(m);
        const saved = saveFacts(await call('save', () => first.session.save())());
        first.session.close();
        return {
          opened: first.opened && again.ok,
          distinct: now !== old,
          old: live.old,
          live: live.now,
          edited,
          saved,
          written: reopened(rt, dest.bytes),
        };
      }),
  },
  {
    // `close()` ends the save source: the store keeps only the subscription of the editor, a
    // source edit arms no autosave, and a save is refused with no write.
    check: 'reports.session.disposed',
    ids: [SESSION_SOURCE],
    state: 'disposed',
    books: [WORKED],
    expected: {
      result: { opened: true, live: 1, edited: true, arms: 0, saved: CLOSED, writes: 0 },
      work: {},
    },
    run: (_pkgs, call, rt, [bytes]) =>
      withEditor(rt, async (m) => {
        const s = await openSession(m, bytes!, 'destination', call, rt);
        call('close', () => s.session.close())();
        const arms = s.schedule.arms;
        const edited = editSource(m);
        const saved = saveFacts(await call('save', () => s.session.save())());
        return {
          opened: s.opened,
          live: m.spy.live(shownStore(m.editor)),
          edited,
          arms: s.schedule.arms - arms,
          saved,
          writes: s.dest.writes,
        };
      }),
  },
];

// ---------------------------------------------------------------- workbookFromTemplate

/** A reset of `ref` on `Data`, or none. */
const resetsOf = (ref: string) => (ref ? [{ sheet: 'Data', ref }] : []);

/** The new workbook from the template with the resets of `ref`, and its reports. */
function fromTemplate(template: Uint8Array, ref: string, call: Call, rt: SourceRuntime) {
  const made = call('workbookFromTemplate', rt.workbookFromTemplate)(template, resetsOf(ref));
  return made.ok
    ? { ok: true, resetRanges: made.resetRanges, reports: reopened(rt, made.bytes) }
    : { ok: false, code: made.code };
}

const RESET_IDS = [TEMPLATE_BOOK, TEMPLATE_RESETS_BOOK, TEMPLATE_SHEET];

const TEMPLATE_CASES: readonly Case[] = [
  {
    // A reset of the source cell `Data!C2` clears it: the new workbook flags the cache.
    check: 'reports.template.reset-source',
    ids: RESET_IDS,
    books: [workedTemplate],
    expected: { result: { ok: true, resetRanges: 1, reports: BOTH_STALE }, work: {} },
    run: (_pkgs, call, rt, [template]) => fromTemplate(template!, 'C2', call, rt),
  },
  {
    // A reset of the source range `Data!C2:C4`: one range, and the cache is flagged.
    check: 'reports.template.reset-range',
    ids: RESET_IDS,
    books: [workedTemplate],
    expected: { result: { ok: true, resetRanges: 1, reports: BOTH_STALE }, work: {} },
    run: (_pkgs, call, rt, [template]) => fromTemplate(template!, 'C2:C4', call, rt),
  },
  {
    // The control: a reset of `Data!A11`, outside the source. No cache is flagged.
    check: 'reports.template.reset-outside',
    ids: RESET_IDS,
    books: [workedTemplate],
    expected: { result: { ok: true, resetRanges: 1, reports: BOTH_UNVERIFIED }, work: {} },
    run: (_pkgs, call, rt, [template]) => fromTemplate(template!, 'A11', call, rt),
  },
  {
    // The control: no reset. The new workbook is the template content, with no flag.
    check: 'reports.template.no-reset',
    ids: [TEMPLATE_BOOK],
    books: [workedTemplate],
    expected: { result: { ok: true, resetRanges: 0, reports: BOTH_UNVERIFIED }, work: {} },
    run: (_pkgs, call, rt, [template]) => fromTemplate(template!, '', call, rt),
  },
  {
    // The same reset through a file session, to an empty destination: the editor shows the new
    // workbook with no undo step, and the first save of the session keeps the flag, so both
    // reports are stale.
    check: 'reports.session.template-reset',
    ids: [SESSION_SOURCE],
    books: [workedTemplate],
    expected: {
      result: {
        opened: true,
        canUndo: false,
        saved: { ok: true, revision: 0, version: 'v1' },
        written: BOTH_STALE,
      },
      work: {},
    },
    run: (_pkgs, call, rt, [template]) =>
      withEditor(rt, async (m) => {
        const session = call('createWorkbookFileSession', (_label: string) =>
          rt.createWorkbookFileSession(m.editor)
        )('autosave none');
        const empty = memoryDestination(null);
        // The resets are a constant of the case: the transcript names them by a label.
        const opened = await call('openFromTemplate', (t: Uint8Array, _resets: string) =>
          session.openFromTemplate(t, resetsOf('C2'), { destination: empty.destination })
        )(template!, 'Data C2');
        flushEditor(m.editor);
        const canUndo = m.editor.snapshot().canUndo;
        const saved = saveFacts(await call('save', () => session.save())());
        session.close();
        return { opened: opened.ok, canUndo, saved, written: reopened(rt, empty.bytes) };
      }),
  },
];

/** Every case of the file session and template callers. */
export const SESSION_TEMPLATE_CASES: readonly Case[] = [...SESSION_CASES, ...TEMPLATE_CASES];
