// The request queue of the save session (change `workbook-everyday-editing`, task 1.2): each
// request takes its place at the call and writes in call order, so an acknowledged revision is
// never written over by an older one; an identical request joins and gets the same promise; a
// close drops the requests that wait; and a recovery copy that is not kept pauses autosave.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  saveXlsx,
  type DestinationWrite,
  type RecoveryStore,
  type WorkbookSaveResult,
  type WorkbookSaveSource,
} from '../index.ts';
import { saveWorkProblems } from '../file/save-session.ts';
import { plainWorkbook } from './file-variants.ts';
import {
  manualSchedule,
  memoryDestination,
  open,
  setB1,
  settle,
  setup,
  storeSource,
} from './save-session-fixtures.ts';

function gate() {
  let open: () => void = () => {};
  const wait = new Promise<void>((r) => (open = r));
  return { wait, open };
}

const b1 = (bytes: Uint8Array) =>
  /<c r="B1"[^>]*><v>([^<]+)/.exec(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!))?.[1];

/** A session whose destination holds the first write until the test opens it. */
function heldFirst(failFirst = false) {
  const s = setup();
  const entered = gate();
  const release = gate();
  const write = s.dest.hooks.write;
  const written: (string | undefined)[] = [];
  let first = true;
  Object.assign(s.dest.hooks, {
    write: async (bytes: Uint8Array, expected: string | null): Promise<DestinationWrite> => {
      if (first) {
        first = false;
        entered.open();
        await release.wait;
        if (failFirst) return { ok: false, reason: 'failed', detail: 'test fault' };
      }
      const r = await write(bytes, expected);
      if (r.ok) written.push(b1(bytes));
      return r;
    },
  });
  return { ...s, entered, release, written };
}

describe('the order of requests', () => {
  test('a save that starts when an earlier one settles never overtakes one that waits', async () => {
    const { store, session, dest, entered, release, written } = heldFirst();
    const saving: boolean[] = [];
    session.subscribe(() => saving.push(session.state().saving));
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    setB1(store, 88);
    const second = session.save();
    setB1(store, 99);
    // A host that saves again as soon as the first result arrives.
    const third = first.then(() => session.save());
    release.open();
    const results = await Promise.all([first, second, third]);
    expect(results.map((r) => r.ok && r.revision)).toEqual([1, 2, 3]);
    expect(written).toEqual(['77', '88', '99']);
    expect(b1(dest.bytes!)).toBe('99');
    expect(session.state()).toMatchObject({ savedRevision: 3, saving: false });
    // `saving` is false once, at the end: never while a request waits.
    expect(saving.filter((x) => !x).length).toBe(1);
    expect(saving.at(-1)).toBe(false);
  });

  test('a listener that saves when saving ends writes after every waiting request', async () => {
    const { store, session, entered, release, written } = heldFirst();
    const later: Promise<WorkbookSaveResult>[] = [];
    session.subscribe(() => {
      if (!session.state().saving && later.length === 0) {
        setB1(store, 100);
        later.push(session.save());
      }
    });
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    setB1(store, 88);
    const second = session.save();
    release.open();
    await Promise.all([first, second]);
    await later[0];
    expect(written).toEqual(['77', '88', '100']);
    expect(session.state().savedRevision).toBe(3);
  });

  test('a failed request does not stop the ones that wait, and a retry writes', async () => {
    const { store, session, entered, release, written } = heldFirst(true);
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    setB1(store, 88);
    const second = session.save();
    const copy = memoryDestination(null);
    const copying = session.saveCopy(copy.destination);
    release.open();
    expect(await first).toMatchObject({ ok: false, code: 'save-failed' });
    expect(await second).toMatchObject({ ok: true, revision: 2 });
    expect((await copying).ok).toBe(true);
    expect(written).toEqual(['88']);
    expect(b1(copy.bytes!)).toBe('88');
    expect(await session.save()).toMatchObject({ ok: true, revision: 2 });
    expect(saveWorkProblems(session.work(), false)).toEqual([]);
  });
});

describe('the receipt of a request', () => {
  test('an identical call gets the same promise, and the bytes are written once', async () => {
    const { store, session, dest, entered, release } = heldFirst();
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    const again = session.save();
    expect(again).toBe(first);
    setB1(store, 88);
    const later = session.save();
    expect(session.save()).toBe(later);
    release.open();
    await later;
    expect(dest.writes).toBe(2);
  });

  test('a save from inside the source joins the request that asked for the bytes', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const dest = memoryDestination(plainWorkbook());
    const inner: Promise<WorkbookSaveResult>[] = [];
    const copy = memoryDestination(null);
    let entered = false;
    const source: WorkbookSaveSource = {
      ...storeSource(store).source,
      bytes: () => {
        if (!entered) {
          entered = true;
          inner.push(session.save(), session.saveCopy(copy.destination));
        }
        return { bytes: saveXlsx(store.package), revision: store.revision };
      },
    };
    const session = createWorkbookSaveSession({
      id: 'r',
      source,
      destination: dest.destination,
      version: 'v1',
    });
    setB1(store, 5);
    const outer = session.save();
    expect(inner[0]).toBe(outer);
    await Promise.all([outer, inner[1]]);
    expect([dest.writes, copy.writes]).toEqual([1, 1]);
  });
});

describe('close and the requests that wait', () => {
  test('the running request settles; those that wait write nothing and hold no bytes', async () => {
    const { store, session, dest, entered, release } = heldFirst();
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    setB1(store, 88);
    const second = session.save();
    const copy = memoryDestination(null);
    const copying = session.saveCopy(copy.destination);
    session.close();
    expect(await second).toEqual({ ok: false, code: 'session-closed' });
    expect(await copying).toEqual({ ok: false, code: 'session-closed' });
    release.open();
    expect(await first).toMatchObject({ ok: true, revision: 1 });
    await settle();
    expect([dest.writes, copy.writes]).toEqual([1, 0]);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
    expect(session.state()).toMatchObject({ saving: false, closed: true });
  });

  test('a listener that throws or leaves does not stop the queue', async () => {
    const { store, session, entered, release, written } = heldFirst();
    session.subscribe(() => {
      throw new Error('listener fault');
    });
    const off = session.subscribe(() => off());
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    setB1(store, 88);
    const second = session.save();
    release.open();
    await Promise.all([first, second]);
    expect(written).toEqual(['77', '88']);
  });
});

describe('recovery copies of several sessions and failures', () => {
  test('sessions that share a store take distinct sequence numbers', async () => {
    const shared = memoryRecoveryStore();
    const policy = { store: shared, maxCopies: 3, maxBytes: 10_000_000 };
    const sessions = ['alpha', 'beta', 'gamma'].map((id) => {
      const store = new WorkbookDocumentStore(open(plainWorkbook()));
      return createWorkbookSaveSession({ id, source: storeSource(store).source, recovery: policy });
    });
    await Promise.all(sessions.map((s) => s.recordRecovery()));
    const sequences = (await shared.list()).map((c) => c.sequence).sort();
    expect(sequences).toEqual([1, 2, 3]);
  });

  test('a recovery copy that the store does not keep pauses autosave', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const inner = memoryRecoveryStore();
    let failing = true;
    const recovery: RecoveryStore = {
      ...inner,
      put: async (copy, bytes) => {
        if (failing) throw new Error('offline');
        return inner.put(copy, bytes);
      },
    };
    const timer = manualSchedule();
    const session = createWorkbookSaveSession({
      id: 'a',
      source: storeSource(store).source,
      recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
      autosave: { mode: 'recovery', delayMs: 10, schedule: timer.schedule },
    });
    setB1(store, 1);
    timer.tick();
    await settle();
    await settle();
    expect(session.state().autosave).toBe('paused');
    expect(session.work().recoveryFailures).toBe(1);
    failing = false;
    session.resumeAutosave();
    timer.tick();
    await settle();
    await settle();
    expect((await inner.list()).length).toBe(1);
    expect(session.state().autosave).toBe('on');
  });

  test('a copy larger than maxBytes counts as not kept', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const session = createWorkbookSaveSession({
      id: 'big',
      source: storeSource(store).source,
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10 },
    });
    expect(await session.recordRecovery()).toBeNull();
    expect(session.work().recoveryFailures).toBe(1);
  });
});

describe('an edit before the session starts', () => {
  test('with baseRevision, autosave starts its delay at once', () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    setB1(store, 613);
    const policy = () => ({
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
      autosave: { mode: 'recovery' as const, delayMs: 10, schedule: manualSchedule().schedule },
    });
    const armed = manualSchedule();
    createWorkbookSaveSession({
      id: 'a',
      source: storeSource(store).source,
      baseRevision: 0,
      ...policy(),
      autosave: { mode: 'recovery', delayMs: 10, schedule: armed.schedule },
    });
    expect(armed.armed).toBe(1);
    const unarmed = manualSchedule();
    createWorkbookSaveSession({
      id: 'b',
      source: storeSource(store).source,
      ...policy(),
      autosave: { mode: 'recovery', delayMs: 10, schedule: unarmed.schedule },
    });
    expect(unarmed.armed).toBe(0);
  });
});
