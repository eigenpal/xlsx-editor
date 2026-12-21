// The save session (change `workbook-everyday-editing`, task 1.2): the consent to an overwrite
// names the exact version that a conflict reported, and the destination compares it when it
// commits; each request writes the revision of its call; and a host function that throws gives
// a typed result.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  MAX_WAITING_SAVES,
  memoryRecoveryStore,
  packageFingerprints,
  type WorkbookDestination,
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

/** A gate that a test opens. */
function gate() {
  let open: () => void = () => {};
  const wait = new Promise<void>((r) => (open = r));
  return { wait, open };
}

describe('the consent to an overwrite', () => {
  test.each(['', 'remote'])(
    'a version of %j distinguishes consent from a plain save',
    async (version) => {
      const doc = new WorkbookDocumentStore(open(plainWorkbook()));
      const writes: (string | null)[] = [];
      const saves = createWorkbookSaveSession({
        id: 'version',
        source: storeSource(doc).source,
        version: 'before',
        destination: {
          version: async () => version,
          async write(_bytes, expected) {
            writes.push(expected);
            return { ok: true, version: 'after' };
          },
        },
      });
      expect(setB1(doc, 123).ok).toBe(true);
      expect(await saves.save()).toMatchObject({ code: 'save-conflict', version });
      const plain = saves.save();
      const consent = saves.save({ overwrite: version });
      expect(await plain).toMatchObject({ code: 'save-conflict', version });
      expect(await consent).toMatchObject({ ok: true, version: 'after' });
      expect(writes).toEqual([version]);
      saves.close();
    }
  );

  /** A session with a conflict open at v2, and the other writer's next bytes. */
  async function conflicted() {
    const s = setup();
    setB1(s.store, 77);
    s.dest.external(plainWorkbook({ activeTab: 1 }));
    expect(await s.session.save()).toMatchObject({ code: 'save-conflict', version: 'v2' });
    return { ...s, later: plainWorkbook({ activeTab: 2 }) };
  }

  test('another writer that commits after the call is never written over', async () => {
    const { dest, session, later } = await conflicted();
    const saving = session.save({ overwrite: 'v2' });
    dest.external(later);
    const r = await saving;
    expect(r).toMatchObject({ ok: false, code: 'save-conflict', version: 'v3' });
    expect([dest.writes, dest.bytes]).toEqual([0, later]);
    expect(session.state()).toMatchObject({ conflict: true, conflictVersion: 'v3' });
    // The consent to v2 is spent: only the newly reported version can be replaced.
    expect(await session.save({ overwrite: 'v2' })).toEqual({
      ok: false,
      code: 'overwrite-refused',
    });
  });

  test('a slow version read that sees the later version still writes nothing', async () => {
    const { dest, session, later } = await conflicted();
    const read = gate();
    const { version, write } = dest.hooks;
    const slow: WorkbookDestination = {
      version: async () => {
        await read.wait;
        return version();
      },
      write,
    };
    // The session reads the version through the same destination object.
    Object.assign(dest.hooks, slow);
    const saving = session.save({ overwrite: 'v2' });
    dest.external(later);
    read.open();
    expect(await saving).toMatchObject({ ok: false, code: 'save-conflict', version: 'v3' });
    expect([dest.writes, dest.bytes]).toEqual([0, later]);
  });

  test('a commit between the version read and the write is refused by the write', async () => {
    const { dest, session, later } = await conflicted();
    const version = dest.hooks.version;
    Object.assign(dest.hooks, {
      version: async () => {
        const v = await version();
        // The other writer commits just after the read.
        if (v === 'v2') dest.external(later);
        return v;
      },
    });
    expect(await session.save({ overwrite: 'v2' })).toMatchObject({
      ok: false,
      code: 'save-conflict',
      version: 'v3',
    });
    expect([dest.writes, dest.bytes]).toEqual([0, later]);
  });

  test('with no later writer, the reported version is replaced once', async () => {
    const { store, dest, session } = await conflicted();
    const listener: Promise<WorkbookSaveResult>[] = [];
    // A listener that asks for the same overwrite again joins the running one.
    const off = session.subscribe(() => {
      if (session.state().saving && listener.length === 0)
        listener.push(session.save({ overwrite: 'v2' }));
    });
    const r = await session.save({ overwrite: 'v2' });
    off();
    expect(r).toMatchObject({ ok: true, revision: 1, version: 'v3' });
    expect(await listener[0]).toEqual(r);
    expect(dest.writes).toBe(1);
    expect(session.state()).toMatchObject({ conflict: false, conflictVersion: null });
    expect(packageFingerprints(open(dest.bytes!))).toEqual(packageFingerprints(store.package));
  });

  test('a copy never records a conflict version, and gives no consent', async () => {
    const { session } = setup();
    const full = memoryDestination(plainWorkbook());
    const r = await session.saveCopy(full.destination);
    expect(r).toMatchObject({ ok: false, code: 'save-conflict', version: 'v1' });
    expect(session.state().conflictVersion).toBeNull();
    expect(await session.save({ overwrite: 'v1' })).toEqual({
      ok: false,
      code: 'overwrite-refused',
    });
  });
});

describe('the revision of a request', () => {
  /** A session whose destination holds each write until the test opens it. */
  function held() {
    const s = setup();
    const entered = gate();
    const release = gate();
    const write = s.dest.hooks.write;
    Object.assign(s.dest.hooks, {
      write: async (bytes: Uint8Array, expected: string | null) => {
        entered.open();
        await release.wait;
        return write(bytes, expected);
      },
    });
    return { ...s, entered, release };
  }
  const b1 = (bytes: Uint8Array) =>
    /<c r="B1"[^>]*><v>([^<]+)/.exec(strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!))?.[1];

  test('a copy that waits for a running save writes the revision of its call', async () => {
    const { store, session, entered, release } = held();
    setB1(store, 77);
    const saving = session.save();
    await entered.wait;
    const copy = memoryDestination(null);
    const copying = session.saveCopy(copy.destination);
    setB1(store, 88);
    await settle();
    // The pinned bytes count while they wait.
    expect(session.work().openHandles).toBe(2);
    release.open();
    expect(await saving).toMatchObject({ ok: true, revision: 1 });
    expect(await copying).toMatchObject({ ok: true, revision: 1 });
    expect(b1(copy.bytes!)).toBe('77');
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
    expect(saveWorkProblems(session.work(), false)).toEqual([]);
  });

  test('a save at a later revision waits and writes its own revision; the same revision joins', async () => {
    const { store, dest, session, entered, release } = held();
    setB1(store, 77);
    const first = session.save();
    await entered.wait;
    const joined = session.save();
    setB1(store, 88);
    const second = session.save();
    setB1(store, 99);
    release.open();
    expect(await joined).toEqual(await first);
    expect(await second).toMatchObject({ ok: true, revision: 2 });
    expect(dest.writes).toBe(2);
    expect(b1(dest.bytes!)).toBe('88');
    // The edit after the last call is not saved.
    expect(session.state().savedRevision).toBe(2);
    expect(store.revision).toBe(3);
  });
});

describe('the bytes that waiting requests hold', () => {
  test('stay within MAX_WAITING_SAVES copies, and none stay after the saves settle', async () => {
    const s = setup();
    const entered = gate();
    const release = gate();
    const write = s.dest.hooks.write;
    Object.assign(s.dest.hooks, {
      write: async (bytes: Uint8Array, expected: string | null) => {
        entered.open();
        await release.wait;
        return write(bytes, expected);
      },
    });
    setB1(s.store, 1);
    const saving = s.session.save();
    await entered.wait;
    const copies = Array.from({ length: MAX_WAITING_SAVES }, () => memoryDestination(null));
    const waiting = copies.map((c) => s.session.saveCopy(c.destination));
    expect(await s.session.saveCopy(memoryDestination(null).destination)).toEqual({
      ok: false,
      code: 'save-busy',
    });
    // A save of the running revision joins it, and holds no bytes of its own.
    const joined = s.session.save();
    await settle();
    expect(s.session.work().openHandles).toBe(MAX_WAITING_SAVES + 1);
    release.open();
    expect((await saving).ok).toBe(true);
    expect(await joined).toEqual(await saving);
    for (const r of await Promise.all(waiting)) expect(r.ok).toBe(true);
    expect(s.session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
    // The limit counts waiting requests only: a new request runs again.
    expect((await s.session.saveCopy(memoryDestination(null).destination)).ok).toBe(true);
  });
});

describe('host functions that throw', () => {
  test.each(['manual', 'tick', 'initial', 'subscribe', 'unsubscribe'] as const)(
    'a source detached during %s cannot write or prevent close',
    async (when) => {
      const doc = new WorkbookDocumentStore(open(plainWorkbook()));
      const dest = memoryDestination(plainWorkbook());
      const clock = manualSchedule();
      const fail = (): never => {
        throw new Error('source detached');
      };
      const source = storeSource(doc).source;
      const saves = createWorkbookSaveSession({
        id: 'closed',
        source: {
          ...source,
          revision: when === 'subscribe' || when === 'unsubscribe' ? source.revision : fail,
          subscribe:
            when === 'subscribe' ? fail : when === 'unsubscribe' ? () => fail : source.subscribe,
        },
        destination: dest.destination,
        version: 'v1',
        ...(when === 'initial' ? { baseRevision: 0 } : {}),
        recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 50000 },
        autosave: { mode: 'destination', delayMs: 100, schedule: clock.schedule },
      });
      expect(setB1(doc, 123).ok).toBe(true);
      if (when === 'manual')
        expect(await saves.save()).toMatchObject({ ok: false, code: 'save-failed' });
      if (when === 'tick') clock.tick();
      if (when !== 'unsubscribe') expect(saves.state().autosave).toBe('paused');
      saves.close();
      expect(saves.state().closed).toBe(true);
      expect(await saves.save()).toMatchObject({ ok: false, code: 'session-closed' });
      expect(dest.writes).toBe(0);
    }
  );

  test('a destination that throws at once gives save-failed', async () => {
    const { store, session, dest } = setup();
    setB1(store, 1);
    const throwing = (): never => {
      throw new Error('no connection');
    };
    Object.assign(dest.hooks, { version: throwing });
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
    Object.assign(dest.hooks, { version: async () => 'v1', write: throwing });
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
    expect(session.work()).toMatchObject({ openHandles: 0 });
  });

  test('a source that throws at once gives save-failed, and no recovery copy', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const src = storeSource(store);
    const source: WorkbookSaveSource = {
      ...src.source,
      bytes: (): never => {
        throw new Error('serializer fault');
      },
    };
    const session = createWorkbookSaveSession({
      id: 't',
      source,
      destination: memoryDestination(plainWorkbook()).destination,
      version: 'v1',
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
    });
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
    expect(await session.saveCopy(memoryDestination(null).destination)).toMatchObject({
      ok: false,
      code: 'save-failed',
    });
    expect(await session.recordRecovery()).toBeNull();
  });

  test('a schedule that throws pauses autosave, and the edit stays', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const session = createWorkbookSaveSession({
      id: 'a',
      source: storeSource(store).source,
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
      autosave: {
        mode: 'recovery',
        delayMs: 10,
        schedule: () => {
          throw new Error('no timers');
        },
      },
    });
    setB1(store, 5);
    expect(store.revision).toBe(1);
    expect(session.state().autosave).toBe('paused');
  });

  test('a bad autosave mode is refused when the session starts', () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    expect(() =>
      createWorkbookSaveSession({
        id: 'a',
        source: storeSource(store).source,
        recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 10_000_000 },
        autosave: {
          mode: 'everywhere' as 'recovery',
          delayMs: 10,
          schedule: manualSchedule().schedule,
        },
      })
    ).toThrow(TypeError);
  });
});
