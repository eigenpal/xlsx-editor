// The bytes that the save session gives the host (change `workbook-everyday-editing`, task 1.2).
// A host may transfer them: the session reads every size before it calls the host, and the
// destination gets its own copy while recovery copies are on, so a failed write still keeps a
// recovery copy. Retention keeps the newest copies only, and a recovery copy that is not kept
// pauses autosave, whichever write failed. `ownedBytes` copies the exact view of any input.

import { describe, expect, test } from 'bun:test';
import { runInNewContext } from 'node:vm';
import { strFromU8, unzipSync, zipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  type RecoveryStore,
  type WorkbookDestination,
  type WorkbookSaveSource,
} from '../index.ts';
import { ownedBytes } from '../file/owned-bytes.ts';
import { plainWorkbook } from './file-variants.ts';
import {
  savedRecoveryBytes,
  manualSchedule,
  memoryDestination,
  open,
  setB1,
  settle,
  storeSource,
} from './save-session-fixtures.ts';
import { c, row } from '../../../../../scripts/fixtures/builder.ts';

/** Detach `bytes`, as a host that transfers them to a worker does, and give the clone. */
const transfer = (bytes: Uint8Array) => structuredClone(bytes, { transfer: [bytes.buffer] });

const b1 = (bytes: Uint8Array | null) =>
  bytes
    ? /<c r="B1"[^>]*><v>([^<]+)/.exec(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)
      )?.[1]
    : null;

/** A session over a plain workbook, with recovery copies and a manual autosave timer. */
function session(options: { maxBytes?: number; store?: RecoveryStore; autosave?: boolean } = {}) {
  const store = new WorkbookDocumentStore(open(plainWorkbook()));
  const src = storeSource(store);
  const dest = memoryDestination(plainWorkbook());
  const recovery = options.store ?? memoryRecoveryStore();
  const timer = manualSchedule();
  const s = createWorkbookSaveSession({
    id: 'tab',
    source: src.source,
    destination: dest.destination,
    version: 'v1',
    recovery: { store: recovery, maxCopies: 3, maxBytes: options.maxBytes ?? 10_000_000 },
    ...(options.autosave
      ? { autosave: { mode: 'recovery' as const, delayMs: 5, schedule: timer.schedule } }
      : {}),
  });
  return { store, dest, recovery, timer, s };
}

describe('a recovery store that transfers the bytes', () => {
  test('keeps the policy, and counts the bytes', async () => {
    const memory = memoryRecoveryStore();
    const store: RecoveryStore = {
      ...memory,
      put: (copy, bytes) => memory.put(copy, transfer(bytes)),
    };
    const { store: doc, s, timer } = session({ store, maxBytes: 5000, autosave: true });
    let size = 0;
    for (const value of [77, 88, 99]) {
      setB1(doc, value);
      timer.tick();
      await settle();
      await settle();
      const [last] = (await memory.list()).slice(-1);
      size = last!.bytes;
    }
    expect(size).toBeGreaterThan(2500);
    const held = await memory.list();
    expect(held.map((c) => c.revision)).toEqual([3]);
    expect(b1(await memory.get(held[0]!))).toBe('99');
    expect(s.work()).toMatchObject({ recoveryCopies: 3, recoveryBytes: 3 * size, prunedCopies: 2 });
    expect(s.state().autosave).toBe('on');
  });
});

describe('a destination that transfers the bytes', () => {
  /** A destination that detaches what it gets, then accepts, fails, or reports a conflict. */
  function transferring(outcome: 'accept' | 'failed' | 'conflict') {
    const d = { kept: null as Uint8Array | null };
    const destination: WorkbookDestination = {
      version: async () => 'v1',
      write: async (bytes) => {
        const mine = transfer(bytes);
        if (outcome === 'failed') return { ok: false, reason: 'failed' };
        if (outcome === 'conflict') return { ok: false, reason: 'conflict' };
        d.kept = mine;
        return { ok: true, version: 'v2' };
      },
    };
    return { d, destination };
  }

  test('a save reports the size that it wrote', async () => {
    const { store, recovery } = session();
    const { d, destination } = transferring('accept');
    const s = createWorkbookSaveSession({
      id: 'tab',
      source: storeSource(store).source,
      destination,
      version: 'v1',
      recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
    });
    setB1(store, 77);
    const saved = await s.save();
    expect(saved).toMatchObject({ ok: true, bytes: d.kept!.length });
    expect(s.work()).toMatchObject({
      outputBytes: d.kept!.length,
      retainedBytes: 0,
      openHandles: 0,
    });
  });

  test.each(['failed', 'conflict'] as const)(
    'a %s write still keeps a recovery copy',
    async (outcome) => {
      const { store, recovery } = session();
      const { destination } = transferring(outcome);
      const s = createWorkbookSaveSession({
        id: 'tab',
        source: storeSource(store).source,
        destination,
        version: 'v1',
        recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
      });
      setB1(store, 77);
      const saved = await s.save();
      expect(saved.ok).toBe(false);
      const id = !saved.ok ? saved.recovery : undefined;
      expect(id).toBeString();
      expect(b1(await savedRecoveryBytes(recovery, id!))).toBe('77');
      expect(s.work()).toMatchObject({ recoveryFailures: 0, retainedBytes: 0, openHandles: 0 });
    }
  );

  test('counts its own copy while the write runs', async () => {
    const { store, dest, s } = session();
    setB1(store, 77);
    dest.hold = true;
    const saving = s.save();
    for (let i = 0; i < 5 && s.work().openHandles < 2; i += 1) await settle();
    const running = s.work();
    expect(running.openHandles).toBe(2);
    expect(running.retainedBytes).toBeGreaterThan(0);
    expect(running.retainedBytes % 2).toBe(0);
    dest.release();
    expect((await saving).ok).toBe(true);
    expect(s.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
  });
});

describe('the copies that stay', () => {
  /** A stored workbook with A1 = `id` on each of `rows` rows: its size grows with `rows`. */
  const book = (id: number, rows: number) =>
    zipSync(
      unzipSync(
        plainWorkbook({
          sheets: [
            {
              name: 'Data',
              rows: Array.from({ length: rows }, (_, i) => row(i + 1, [c(`A${i + 1}`, id)])).join(
                ''
              ),
            },
          ],
        })
      ),
      { level: 0 }
    );
  const a = book(11, 1);
  const b = book(22, 20);
  const third = book(33, 4);
  const orders = [
    [a, b, third],
    [a, third, b],
    [b, a, third],
    [b, third, a],
    [third, a, b],
    [third, b, a],
  ];

  test.each(orders.map((o, i) => [i, o] as const))(
    'order %i keeps the newest copies that fit',
    async (_, list) => {
      let revision = 0;
      const source: WorkbookSaveSource = {
        revision: () => revision,
        bytes: () => ({ revision, bytes: list[revision - 1]! }),
        busy: () => false,
        subscribe: () => () => {},
      };
      const store = memoryRecoveryStore();
      const maxBytes = a.length + b.length;
      const s = createWorkbookSaveSession({
        id: 's',
        source,
        recovery: { store, maxCopies: 3, maxBytes },
      });
      for (const _ of list) {
        revision += 1;
        expect(await s.recordRecovery()).toBeString();
      }
      // The newest copies whose sizes fit, without a gap.
      const kept: number[] = [];
      let total = 0;
      for (let i = list.length - 1; i >= 0 && total + list[i]!.length <= maxBytes; i -= 1) {
        total += list[i]!.length;
        kept.unshift(i + 1);
      }
      expect((await store.list()).map((copy) => copy.revision)).toEqual(kept);
    }
  );
});

describe('a recovery copy that is not kept after a copy fails', () => {
  test.each(['failed', 'conflict'] as const)('a %s copy pauses autosave', async (outcome) => {
    const memory = memoryRecoveryStore();
    const store: RecoveryStore = {
      ...memory,
      put: async () => {
        throw new Error('store down');
      },
    };
    const { store: doc, s } = session({ store, autosave: true });
    setB1(doc, 77);
    const other: WorkbookDestination = {
      version: async () => null,
      write: async () => ({ ok: false, reason: outcome }),
    };
    const copied = await s.saveCopy(other);
    expect(copied.ok).toBe(false);
    expect(s.work().recoveryFailures).toBe(1);
    expect(s.state().autosave).toBe('paused');
  });
});

describe('an owned copy of the input', () => {
  test('copies the exact view, into an ordinary array with its own buffer', () => {
    const base = new Uint8Array([9, 1, 2, 3, 4, 9]);
    class Aliasing extends Uint8Array {
      override slice() {
        return this;
      }
      override get length() {
        return 99;
      }
    }
    const inputs: Record<string, unknown> = {
      'an offset view': base.subarray(1, 5),
      'a subclass': new Aliasing(base.buffer, 1, 4),
      'an array of another window': runInNewContext('new Uint8Array([1, 2, 3, 4])'),
      'a buffer of another window': runInNewContext('new Uint8Array([1, 2, 3, 4]).buffer'),
    };
    for (const [name, input] of Object.entries(inputs)) {
      const own = ownedBytes(input);
      if (!own.ok) throw new Error(name);
      expect([name, [...own.bytes]]).toEqual([name, [1, 2, 3, 4]]);
      expect(own.bytes.constructor).toBe(Uint8Array);
      expect(own.bytes.buffer).not.toBe(base.buffer);
      base[1] = 7;
      expect(own.bytes[0]).toBe(1);
      base[1] = 1;
    }
  });

  test('refuses other values, and a value past the limit before any copy', () => {
    const detached = new Uint8Array(4);
    transfer(detached);
    const fake = { [Symbol.toStringTag]: 'Uint8Array', length: 4, 0: 1 };
    for (const input of [detached, fake, new Uint8ClampedArray(4), 'bytes', null]) {
      expect(ownedBytes(input)).toEqual({ ok: false, code: 'not-a-package' });
    }
    expect(ownedBytes(new Uint8Array(10), 5)).toEqual({ ok: false, code: 'package-too-large' });
  });
});
