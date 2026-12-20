// The ownership of bytes at each public boundary of the save session (change
// `workbook-everyday-editing`, task 1.2). The session takes an ordinary copy of what a source
// gives, the destination gets its own ordinary copy while recovery copies are on, and the memory
// store copies on `put` and on each `get`. A `Buffer` or another subclass whose `slice` shares
// its memory, a host that clears or transfers its array, or a source that reuses its array never
// changes a recovery copy, and a failed save never replaces the last valid copy with a broken one.

import { describe, expect, test } from 'bun:test';
import { Buffer } from 'node:buffer';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  readXlsx,
  saveXlsx,
  type DestinationWrite,
  type WorkbookSaveSource,
} from '../index.ts';
import { handOver, takeBytes } from '../file/owned-bytes.ts';
import { plainWorkbook } from './file-variants.ts';
import {
  savedRecoveryBytes,
  manualSchedule,
  open,
  setB1,
  settle,
} from './save-session-fixtures.ts';

/** A subclass whose `slice` gives a view over the same memory, as `Buffer` does. */
class Aliasing extends Uint8Array {
  override slice(start = 0, end = this.length) {
    return this.subarray(start, end);
  }
}

const kinds = {
  'a plain array': (bytes: Uint8Array) => bytes,
  'a Buffer': (bytes: Uint8Array) => Buffer.from(bytes.buffer, bytes.byteOffset, bytes.length),
  'an aliasing subclass': (bytes: Uint8Array) => new Aliasing(bytes),
};
const kindList = Object.entries(kinds);

/** B1 of the first sheet, or why the bytes do not read. */
const b1 = (bytes: Uint8Array | null) => {
  if (!bytes) return 'absent';
  const read = readXlsx(bytes);
  if (!read.ok) return `invalid:${read.error.reason}`;
  const xml = strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!);
  return /<c r="B1"[^>]*><v>([^<]+)/.exec(xml)?.[1] ?? 'empty';
};

/** A source over a store that gives a fresh snapshot of each revision, as `wrap` makes it. */
function snapshotSource(store: WorkbookDocumentStore, wrap: (b: Uint8Array) => Uint8Array) {
  const given: Uint8Array[] = [];
  const source: WorkbookSaveSource = {
    revision: () => store.revision,
    bytes: () => {
      const bytes = wrap(new Uint8Array(saveXlsx(store.package)));
      given.push(bytes);
      return { revision: store.revision, bytes };
    },
    busy: () => false,
    subscribe: (listener) => store.subscribe(() => listener()),
  };
  return { source, given };
}

/** Destinations that damage the array they get, then refuse the write. */
const refusing: Record<string, (out: Uint8Array) => DestinationWrite> = {
  'clears its array and fails': (out) => {
    out.fill(0);
    return { ok: false, reason: 'failed' };
  },
  'transfers its array and fails': (out) => {
    structuredClone(out.buffer, { transfer: [out.buffer] });
    return { ok: false, reason: 'failed' };
  },
  'clears its array and reports a conflict': (out) => {
    out.fill(0);
    return { ok: false, reason: 'conflict' };
  },
};
const cases = kindList.flatMap(([kind, wrap]) =>
  Object.entries(refusing).map(([how, write]) => [kind, how, wrap, write] as const)
);

describe('a failed save keeps a recovery copy that opens', () => {
  test.each(cases)('from %s, when the destination %s', async (_, __, wrap, refuse) => {
    const destination = plainWorkbook();
    const store = new WorkbookDocumentStore(open(destination));
    const recovery = memoryRecoveryStore();
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: snapshotSource(store, wrap).source,
      destination: {
        version: async () => 'v1',
        write: async (out) => refuse(out),
      },
      recovery: { store: recovery, maxCopies: 1, maxBytes: 50_000 },
    });
    expect(setB1(store, 77).ok).toBe(true);
    const first = await session.recordRecovery();
    expect(b1(await savedRecoveryBytes(recovery, first!))).toBe('77');
    expect(setB1(store, 88).ok).toBe(true);
    const saved = await session.save();
    expect(saved.ok).toBe(false);
    const id = !saved.ok ? saved.recovery : undefined;
    expect(id).toBeString();
    expect(b1(await savedRecoveryBytes(recovery, id!))).toBe('88');
    expect(b1(destination)).toBe('10');
    expect((await recovery.list()).map((c) => c.id)).toEqual([id!]);
    expect(session.work()).toMatchObject({ recoveryFailures: 0, openHandles: 0, retainedBytes: 0 });
  });
});

describe('a source that reuses its array', () => {
  test.each(kindList)('a save writes the bytes of the call from %s', async (_, wrap) => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const { source, given } = snapshotSource(store, wrap);
    let written: Uint8Array | null = null;
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source,
      destination: {
        version: async () => 'v1',
        write: async (out) => {
          // The source has cleared the array that it gave, before the write.
          for (const bytes of given) bytes.fill(0);
          written = new Uint8Array(out);
          return { ok: true, version: 'v2' };
        },
      },
    });
    expect(setB1(store, 77).ok).toBe(true);
    expect((await session.save()).ok).toBe(true);
    expect(b1(written)).toBe('77');
  });

  test.each(kindList)('an autosave copy from %s keeps the bytes of the call', async (_, wrap) => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const { source, given } = snapshotSource(store, wrap);
    const recovery = memoryRecoveryStore();
    const timer = manualSchedule();
    const session = createWorkbookSaveSession({
      id: 'tab',
      source,
      recovery: { store: recovery, maxCopies: 3, maxBytes: 50_000 },
      autosave: { mode: 'recovery', delayMs: 5, schedule: timer.schedule },
    });
    expect(setB1(store, 77).ok).toBe(true);
    timer.tick();
    await settle();
    await settle();
    for (const bytes of given) bytes.fill(0);
    const [copy] = await recovery.list();
    expect(b1(await recovery.get(copy!))).toBe('77');
    expect(session.work().recoveryFailures).toBe(0);
  });

  test('a value that is no byte array gives output-unreadable, and writes nothing', async () => {
    let writes = 0;
    const session = createWorkbookSaveSession({
      id: 'tab',
      version: 'v1',
      source: {
        revision: () => 1,
        bytes: () => ({ revision: 1, bytes: 'PK' as unknown as Uint8Array }),
        busy: () => false,
        subscribe: () => () => {},
      },
      destination: {
        version: async () => 'v1',
        write: async () => {
          writes += 1;
          return { ok: true, version: 'v2' };
        },
      },
    });
    expect(await session.save()).toMatchObject({ ok: false, code: 'output-unreadable' });
    expect(writes).toBe(0);
  });
});

describe('the memory recovery store', () => {
  test.each(kindList)(
    'keeps its own bytes of %s, and gives a copy on each read',
    async (_, wrap) => {
      const store = memoryRecoveryStore();
      const bytes = wrap(new Uint8Array(plainWorkbook()));
      const copy = {
        id: '1',
        session: 'tab',
        sequence: 1,
        revision: 1,
        bytes: bytes.length,
        reason: 'autosave' as const,
      };
      await store.put(copy, bytes);
      bytes.fill(0);
      const first = await store.get(copy);
      expect(first!.constructor).toBe(Uint8Array);
      first!.fill(0);
      expect(b1(await store.get(copy))).toBe('10');
    }
  );

  test('refuses a value that is no byte array', async () => {
    const store = memoryRecoveryStore();
    const copy = {
      id: '1',
      session: 'tab',
      sequence: 1,
      revision: 1,
      bytes: 2,
      reason: 'autosave' as const,
    };
    await expect(store.put(copy, 'PK' as unknown as Uint8Array)).rejects.toThrow();
    expect(await store.list()).toEqual([]);
  });
});

describe('bytes that an engine producer hands over', () => {
  test('are taken once without a copy, then copied', () => {
    const bytes = handOver(new Uint8Array([1, 2, 3]));
    const first = takeBytes(bytes);
    const second = takeBytes(bytes);
    expect(first.ok && first.bytes).toBe(bytes);
    expect(second.ok && second.bytes).not.toBe(bytes);
    expect(second.ok && [...second.bytes]).toEqual([1, 2, 3]);
  });
});
