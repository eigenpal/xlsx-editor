// The bytes that the save session holds before a source result settles (change
// `workbook-everyday-editing`, task 1.2). Captured bytes count in `work()` until the request
// ends, a dropped request releases them at once, recovery copies that run are bounded, autosave
// waits while one runs and then takes the latest revision, and a result that gives its bytes two
// ways is refused.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  saveXlsx,
  type RecoveryStore,
  type WorkbookSaveSource,
  type WorkbookByteCapture,
  type WorkbookSourceBytes,
} from '../index.ts';
import { handOver } from '../file/owned-bytes.ts';
import { MAX_WAITING_SAVES, saveWorkProblems } from '../file/save-policy.ts';
import { plainWorkbook } from './file-variants.ts';
import { manualSchedule, memoryDestination, open, setB1, settle } from './save-session-fixtures.ts';

const b1 = (bytes: Uint8Array | null) =>
  bytes
    ? /<c r="B1"[^>]*><v>([^<]+)/.exec(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)
      )?.[1]
    : null;

const collect = async () => {
  for (let i = 0; i < 6; i += 1) {
    await Bun.sleep(4);
    Bun.gc(true);
  }
};

/** A source that captures at once and resolves only when the test says so. */
function heldSource(store: WorkbookDocumentStore) {
  const pending: (() => void)[] = [];
  const given: WeakRef<Uint8Array>[] = [];
  let calls = 0;
  const source: WorkbookSaveSource = {
    revision: () => store.revision,
    bytes: (_automatic, capture) => {
      calls += 1;
      const revision = store.revision;
      // Handed over, so that the test can watch the very array that the session holds.
      const bytes = handOver(saveXlsx(store.package));
      given.push(new WeakRef(bytes));
      capture(bytes);
      return new Promise<WorkbookSourceBytes>((resolve) =>
        pending.push(() => resolve({ revision }))
      );
    },
    busy: () => false,
    subscribe: (listener) => store.subscribe(() => listener()),
  };
  return { source, pending, given, calls: () => calls };
}

describe('bytes captured before the result settles', () => {
  test('count in work(), and a close releases those of the requests that wait', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const held = heldSource(store);
    const destination = memoryDestination(plainWorkbook());
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: held.source,
      destination: destination.destination,
    });
    const saves = [];
    for (let i = 1; i <= MAX_WAITING_SAVES + 1; i += 1) {
      expect(setB1(store, 100 + i).ok).toBe(true);
      saves.push(session.save());
    }
    const running = session.work();
    expect(running.openHandles).toBe(MAX_WAITING_SAVES + 1);
    expect(running.retainedBytes).toBeGreaterThan(MAX_WAITING_SAVES * 1000);
    session.close();
    for (const waiting of saves.slice(1))
      expect(await waiting).toEqual({ ok: false, code: 'session-closed' });
    await collect();
    // The running save keeps its bytes; the four that waited hold none, before their sources settle.
    expect(held.given.slice(1).filter((ref) => ref.deref() !== undefined)).toHaveLength(0);
    for (const resolve of held.pending) resolve();
    expect(await saves[0]).toMatchObject({ ok: true, revision: 1 });
    expect(b1(destination.bytes)).toBe('101');
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});

describe('recovery copies that run', () => {
  /** A store whose first `put` waits until the test releases it. */
  function blockedStore() {
    const memory = memoryRecoveryStore();
    let release: () => void = () => {};
    const gate = new Promise<void>((resolve) => (release = resolve));
    let first = true;
    const store: RecoveryStore = {
      ...memory,
      put: async (copy, bytes) => {
        if (first) {
          first = false;
          await gate;
        }
        return memory.put(copy, bytes);
      },
    };
    return { store, release: () => release() };
  }

  test('autosave waits while one runs, then takes the latest revision', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    let calls = 0;
    const source: WorkbookSaveSource = {
      revision: () => doc.revision,
      bytes: () => {
        calls += 1;
        return { bytes: saveXlsx(doc.package), revision: doc.revision };
      },
      busy: () => false,
      subscribe: (listener) => doc.subscribe(() => listener()),
    };
    const { store, release } = blockedStore();
    const timer = manualSchedule();
    const session = createWorkbookSaveSession({
      id: 'tab',
      source,
      recovery: { store, maxCopies: 1, maxBytes: 5000 },
      autosave: { mode: 'recovery', delayMs: 1000, schedule: timer.schedule },
    });
    for (let i = 1; i <= 16; i += 1) {
      expect(setB1(doc, 100 + i).ok).toBe(true);
      timer.tick();
      await settle();
    }
    expect(calls).toBe(1);
    const running = session.work();
    expect(running).toMatchObject({ openHandles: 1, recoveryHandles: 1 });
    expect(running.retainedBytes).toBeGreaterThan(1000);
    // The buffer of a recovery copy that runs is no abandoned save buffer.
    expect(saveWorkProblems(running, session.state().saving)).toEqual([]);
    release();
    await settle();
    await settle();
    timer.tick();
    await settle();
    await settle();
    expect(calls).toBe(2);
    const copies = await store.list();
    expect(copies.map((c) => c.revision)).toEqual([16]);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0, recoveryFailures: 0 });
  });

  test('explicit calls are bounded, and the call past the bound keeps no copy', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const held = heldSource(doc);
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: held.source,
      recovery: { store: memoryRecoveryStore(), maxCopies: 1, maxBytes: 50_000 },
    });
    const calls = [];
    for (let i = 1; i <= MAX_WAITING_SAVES + 2; i += 1) {
      expect(setB1(doc, 100 + i).ok).toBe(true);
      calls.push(session.recordRecovery());
    }
    expect(held.calls()).toBe(MAX_WAITING_SAVES);
    expect(await calls.at(-1)).toBeNull();
    expect(session.work().openHandles).toBe(MAX_WAITING_SAVES);
    for (const resolve of held.pending) resolve();
    await Promise.all(calls);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0, recoveryFailures: 0 });
  });

  test('a close releases the bytes of a copy whose result has not settled', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const held = heldSource(doc);
    const recovery = memoryRecoveryStore();
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: held.source,
      recovery: { store: recovery, maxCopies: 1, maxBytes: 50_000 },
    });
    expect(setB1(doc, 77).ok).toBe(true);
    const recorded = session.recordRecovery();
    session.close();
    await collect();
    expect(held.given[0]!.deref()).toBeUndefined();
    for (const resolve of held.pending) resolve();
    expect(await recorded).toBeNull();
    expect(await recovery.list()).toEqual([]);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0, recoveryFailures: 0 });
  });
});

describe('a result that gives its bytes two ways', () => {
  test.each([
    ['deferred', true],
    ['synchronous', false],
  ] as const)('a %s result with bytes after a capture gives save-failed', async (_, deferred) => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const destination = memoryDestination(plainWorkbook());
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: {
        revision: () => store.revision,
        bytes: (_automatic, capture) => {
          const bytes = saveXlsx(store.package);
          capture(bytes);
          const result = { bytes, revision: store.revision };
          return deferred ? Promise.resolve(result) : result;
        },
        busy: () => false,
        subscribe: (listener) => store.subscribe(() => listener()),
      },
      destination: destination.destination,
    });
    expect(setB1(store, 77).ok).toBe(true);
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
    expect(destination.writes).toBe(0);
  });
});

describe('a close inside the source call', () => {
  test.each(['before', 'after'] as const)(
    'releases bytes captured %s the close, before the source settles',
    async (when) => {
      const given: WeakRef<Uint8Array>[] = [];
      let settle: () => void = () => {};
      const session = createWorkbookSaveSession({
        id: 'tab',
        version: 'v1',
        source: {
          revision: () => 1,
          bytes: (_automatic, capture) => {
            const give = () => {
              const bytes = handOver(new Uint8Array(plainWorkbook()));
              given.push(new WeakRef(bytes));
              capture(bytes);
            };
            if (when === 'before') give();
            session.close();
            if (when === 'after') give();
            return new Promise<WorkbookSourceBytes>(
              (resolve) => (settle = () => resolve({ revision: 1 }))
            );
          },
          busy: () => false,
          subscribe: () => () => {},
        },
        destination: {
          version: async () => 'v1',
          write: async () => {
            throw new Error('no write after close');
          },
        },
      });
      expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
      await collect();
      expect(given.filter((ref) => ref.deref() !== undefined)).toHaveLength(0);
      expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
      settle();
    }
  );

  test('a recovery copy whose bytes come after the close is not written', async () => {
    const recovery = memoryRecoveryStore();
    let go: () => void = () => {};
    const gate = new Promise<void>((resolve) => (go = resolve));
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: {
        revision: () => 1,
        bytes: async (_automatic, capture) => {
          session.close();
          await gate;
          capture(plainWorkbook());
          return { revision: 1 };
        },
        busy: () => false,
        subscribe: () => () => {},
      },
      recovery: { store: recovery, maxCopies: 1, maxBytes: 50_000 },
    });
    const recorded = session.recordRecovery();
    go();
    expect(await recorded).toBeNull();
    expect(await recovery.list()).toEqual([]);
    expect(session.work()).toMatchObject({
      recoveryCopies: 0,
      recoveryFailures: 0,
      openHandles: 0,
    });
  });
});

describe('a close from another source callback', () => {
  const cases = [
    ['revision', 'save'],
    ['busy', 'save'],
    ['busy', 'saveCopy'],
  ] as const;

  test.each(cases)('a close in %s during %s starts no write', async (where, method) => {
    let writes = 0;
    const bytes = plainWorkbook();
    const target = {
      version: async () => null,
      write: async () => {
        writes += 1;
        return { ok: true as const, version: 'v2' };
      },
    };
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: {
        revision: () => {
          if (where === 'revision') session.close();
          return 1;
        },
        busy: () => {
          if (where === 'busy') session.close();
          return false;
        },
        bytes: () => ({ bytes, revision: 1 }),
        subscribe: () => () => {},
      },
      destination: target,
    });
    const result = method === 'save' ? session.save() : session.saveCopy(target);
    expect(await result).toEqual({ ok: false, code: 'session-closed' });
    expect(writes).toBe(0);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});

describe('the count of the bytes of a request', () => {
  const methods = ['save', 'saveCopy', 'recordRecovery'] as const;
  const gives = [
    'a synchronous result',
    'a capture, then a synchronous result',
    'a capture, then a deferred result',
  ] as const;
  const cases = methods.flatMap((method) => gives.map((give) => [method, give] as const));

  test.each(cases)('%s from %s has no gap before the write', async (method, give) => {
    const bytes = plainWorkbook();
    let writing = false;
    const target = {
      version: async () => null,
      write: async () => {
        writing = true;
        return { ok: true as const, version: 'v2' };
      },
    };
    const memory = memoryRecoveryStore();
    const store: RecoveryStore = {
      ...memory,
      put: (copy, given) => {
        writing = true;
        return memory.put(copy, given);
      },
    };
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: {
        revision: () => 1,
        busy: () => false,
        subscribe: () => () => {},
        bytes: (_automatic, capture) => {
          if (give === 'a synchronous result') return { bytes, revision: 1 };
          capture(bytes);
          return give === 'a capture, then a deferred result'
            ? Promise.resolve({ revision: 1 })
            : { revision: 1 };
        },
      },
      destination: target,
      recovery: { store, maxCopies: 1, maxBytes: 50_000 },
    });
    let done = false;
    const call =
      method === 'saveCopy'
        ? session.saveCopy(target)
        : method === 'save'
          ? session.save()
          : session.recordRecovery();
    void call.then(() => (done = true));
    const counted: number[] = [];
    for (let i = 0; i < 20 && !writing && !done; i += 1) {
      counted.push(session.work().retainedBytes);
      await Promise.resolve();
    }
    expect(counted.length).toBeGreaterThan(0);
    expect(counted.every((size) => size === bytes.length)).toBe(true);
    await call;
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});

describe('capture functions that a source keeps after close', () => {
  test.each(['save', 'recordRecovery'] as const)(
    'keep no source, no bytes, and no session after %s',
    async (method) => {
      const kept: WorkbookByteCapture[] = [];
      const refs = await (async () => {
        const bytes = new Uint8Array(plainWorkbook());
        const source: WorkbookSaveSource & { readonly data: Uint8Array } = {
          data: bytes,
          revision: () => 1,
          busy: () => false,
          subscribe: () => () => {},
          bytes(_automatic, capture) {
            kept.push(capture);
            capture(this.data);
            return Promise.resolve({ revision: 1 });
          },
        };
        const session = createWorkbookSaveSession({
          id: 'tab',
          source,
          destination: {
            version: async () => null,
            write: async () => ({ ok: true, version: 'v2' }),
          },
          recovery: { store: memoryRecoveryStore(), maxCopies: 1, maxBytes: 50_000 },
        });
        const result = method === 'save' ? await session.save() : await session.recordRecovery();
        expect(result).toBeTruthy();
        session.close();
        return [new WeakRef(source), new WeakRef(bytes), new WeakRef(session)];
      })();
      await collect();
      expect(kept).toHaveLength(1);
      expect(refs.filter((ref) => ref.deref() !== undefined)).toHaveLength(0);
    }
  );
});
