// When the save session owns the bytes of a source (change `workbook-everyday-editing`, task
// 1.2): from a synchronous result, or from a call of `capture`. A source that reuses or transfers
// one array for each request, also in the same turn, never sends a later revision under an
// earlier one. A deferred result that carries its bytes is refused, and writes nothing.

import { describe, expect, test } from 'bun:test';
import { Buffer } from 'node:buffer';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  readXlsx,
  saveXlsx,
  type WorkbookSaveSource,
} from '../index.ts';
import { handOver } from '../file/owned-bytes.ts';
import type { WorkbookByteCapture, WorkbookSourceBytes } from '../file/source-bytes.ts';
import { plainWorkbook } from './file-variants.ts';
import { savedRecoveryBytes, memoryDestination, open, setB1 } from './save-session-fixtures.ts';

const b1 = (bytes: Uint8Array | null) => {
  if (!bytes) return 'absent';
  if (!readXlsx(bytes).ok) return 'invalid';
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
  return /<c r="B1"[^>]*><v>([^<]+)/.exec(xml)?.[1] ?? 'empty';
};

type Kind = 'a Uint8Array' | 'a Buffer';
type Give = 'a synchronous result' | 'capture, then a deferred result';
type After = 'reuses its array' | 'transfers its array';

/**
 * A source that writes each revision into a view of one pool array, and gives that view. On the
 * next call it reuses the pool, or first transfers it away and takes a new one.
 */
function poolSource(store: WorkbookDocumentStore, kind: Kind, give: Give, after: After) {
  const alloc = () => (kind === 'a Buffer' ? Buffer.alloc(60_000) : new Uint8Array(60_000));
  let pool = alloc();
  let calls = 0;
  const source: WorkbookSaveSource = {
    revision: () => store.revision,
    bytes: (_automatic, capture) => {
      if (calls++ > 0 && after === 'transfers its array') {
        structuredClone(pool.buffer, { transfer: [pool.buffer] });
        pool = alloc();
      }
      const snapshot = saveXlsx(store.package);
      pool.set(snapshot, 20);
      const view = pool.subarray(20, 20 + snapshot.length);
      const revision = store.revision;
      if (give === 'a synchronous result') return { bytes: view, revision };
      capture(view);
      return Promise.resolve({ revision });
    },
    busy: () => false,
    subscribe: (listener) => store.subscribe(() => listener()),
  };
  return source;
}

const cases = (['a Uint8Array', 'a Buffer'] as const).flatMap((kind) =>
  (['a synchronous result', 'capture, then a deferred result'] as const).flatMap((give) =>
    (['reuses its array', 'transfers its array'] as const).map(
      (after) => [kind, give, after] as const
    )
  )
);

describe('a source that gives one array for each request', () => {
  test.each(cases)('%s through %s, which %s in the same turn', async (kind, give, after) => {
    const destination = memoryDestination(plainWorkbook());
    const copy = memoryDestination(null);
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const recovery = memoryRecoveryStore();
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: poolSource(store, kind, give, after),
      destination: destination.destination,
      recovery: { store: recovery, maxCopies: 3, maxBytes: 60_000 },
    });
    expect(setB1(store, 77).ok).toBe(true);
    const saved = session.save();
    // In the same turn: a later revision for a recovery copy and for a copy only.
    expect(setB1(store, 88).ok).toBe(true);
    const recorded = session.recordRecovery();
    const copied = session.saveCopy(copy.destination);
    expect(await saved).toMatchObject({ ok: true, revision: 1 });
    expect(await copied).toMatchObject({ ok: true, revision: 2 });
    const id = await recorded;
    expect(b1(destination.bytes)).toBe('77');
    expect(b1(await savedRecoveryBytes(recovery, id!))).toBe('88');
    expect(b1(copy.bytes)).toBe('88');
    expect(session.state().savedRevision).toBe(1);
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});

describe('a deferred result that carries its bytes', () => {
  const deferred = (store: WorkbookDocumentStore): WorkbookSaveSource => ({
    revision: () => store.revision,
    bytes: async () => ({ bytes: saveXlsx(store.package), revision: store.revision }),
    busy: () => false,
    subscribe: (listener) => store.subscribe(() => listener()),
  });

  test('a save gives save-failed, and writes nothing', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const destination = memoryDestination(plainWorkbook());
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: deferred(store),
      destination: destination.destination,
    });
    expect(setB1(store, 77).ok).toBe(true);
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-failed' });
    expect(destination.writes).toBe(0);
  });

  test('a recovery copy is not kept, and counts a failure', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const recovery = memoryRecoveryStore();
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: deferred(store),
      recovery: { store: recovery, maxCopies: 3, maxBytes: 60_000 },
    });
    expect(setB1(store, 77).ok).toBe(true);
    expect(await session.recordRecovery()).toBeNull();
    expect(await recovery.list()).toEqual([]);
    expect(session.work().recoveryFailures).toBe(1);
  });

  test('a capture after the result settled counts for nothing', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const destination = memoryDestination(plainWorkbook());
    let late: (() => void) | null = null;
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: {
        revision: () => store.revision,
        bytes: (_automatic, capture) => {
          late = () => capture(saveXlsx(store.package));
          return Promise.resolve({ revision: store.revision });
        },
        busy: () => false,
        subscribe: (listener) => store.subscribe(() => listener()),
      },
      destination: destination.destination,
    });
    expect(setB1(store, 77).ok).toBe(true);
    const saving = session.save();
    expect(await saving).toMatchObject({ ok: false, code: 'save-failed' });
    late!();
    expect(destination.writes).toBe(0);
  });
});

describe('a capture function that the source keeps', () => {
  type End = 'a result' | 'a refusal' | 'a rejection' | 'a throw' | 'a deferred result with bytes';
  const ends: readonly End[] = [
    'a result',
    'a refusal',
    'a rejection',
    'a throw',
    'a deferred result with bytes',
  ];

  test('holds no bytes after the request ends, on every path', async () => {
    const kept: WorkbookByteCapture[] = [];
    const given: WeakRef<Uint8Array>[] = [];
    let end: End = 'a result';
    let revision = 0;
    // Each array goes to the session without a copy (`handOver`), so the test can watch it.
    const give = (capture: WorkbookByteCapture) => {
      const bytes = handOver(new Uint8Array(plainWorkbook()));
      given.push(new WeakRef(bytes));
      capture(bytes);
    };
    const source: WorkbookSaveSource = {
      revision: () => revision,
      bytes: (_automatic, capture): Promise<WorkbookSourceBytes> => {
        kept.push(capture);
        give(capture);
        if (end === 'a refusal') return Promise.resolve({ refused: 'not-ready' });
        if (end === 'a rejection') return Promise.reject(new Error('offline'));
        if (end === 'a throw') throw new Error('serializer fault');
        if (end === 'a deferred result with bytes')
          return Promise.resolve({ revision, bytes: new Uint8Array(4) });
        return Promise.resolve({ revision });
      },
      busy: () => false,
      subscribe: () => () => {},
    };
    let version: string | null = null;
    const session = createWorkbookSaveSession({
      id: 'tab',
      source,
      destination: {
        version: async () => version,
        write: async () => {
          version = `v${revision}`;
          return { ok: true, version };
        },
      },
      recovery: { store: memoryRecoveryStore(), maxCopies: 3, maxBytes: 60_000 },
    });
    for (const next of ends) {
      end = next;
      revision += 1;
      await session.save();
      await session.recordRecovery();
    }
    session.close();
    for (let i = 0; i < 6; i += 1) {
      await Bun.sleep(4);
      Bun.gc(true);
    }
    expect(kept).toHaveLength(2 * ends.length);
    expect(given.filter((ref) => ref.deref() !== undefined)).toHaveLength(0);
    // A late call of a kept function changes nothing.
    for (const capture of kept) capture(new Uint8Array(4));
    expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});
