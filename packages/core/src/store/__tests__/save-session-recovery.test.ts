// Recovery ownership of the save session (change `workbook-everyday-editing`, task 1.2): each
// session allocates its own owner against every record of the store, never writes over an id
// that the store holds, and removes only the copies that it wrote. A shared label, a stale record
// of an earlier page, or a record with no owner is never removed. The policies are copied when
// the session starts, and every path of a request releases the bytes that it pinned.

import { describe, expect, test } from 'bun:test';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  type RecoveryCopy,
  type RecoveryStore,
  type WorkbookSaveSource,
} from '../index.ts';
import { plainWorkbook } from './file-variants.ts';
import {
  manualSchedule,
  memoryDestination,
  open,
  setB1,
  settle,
  storeSource,
} from './save-session-fixtures.ts';

const policy = (store: RecoveryStore) => ({ store, maxCopies: 2, maxBytes: 10_000_000 });

/** A session over a plain workbook with its own destination at v1. */
function session(label: string, store: RecoveryStore) {
  const doc = new WorkbookDocumentStore(open(plainWorkbook()));
  const dest = memoryDestination(plainWorkbook());
  const saves = createWorkbookSaveSession({
    id: label,
    source: storeSource(doc).source,
    destination: dest.destination,
    version: 'v1',
    recovery: policy(store),
  });
  return { doc, dest, saves };
}

/** A store that checks each put: the id must be new, and is recorded. */
function checkedStore(seed: readonly RecoveryCopy[] = []) {
  const inner = memoryRecoveryStore();
  const puts: string[] = [];
  const store: RecoveryStore = {
    ...inner,
    put: async (copy, bytes) => {
      const ids = (await inner.list()).map((c) => c.id);
      if (ids.includes(copy.id)) throw new Error(`put over ${copy.id}`);
      puts.push(copy.id);
      return inner.put(copy, bytes);
    },
  };
  return {
    store,
    puts,
    inner,
    async seed() {
      for (const copy of seed) await inner.put(copy, new Uint8Array([1, 2, 3]));
    },
  };
}

describe('recovery ownership', () => {
  test.each([1, 2])(
    'discarding revision %i makes room for another recovery copy',
    async (discarded) => {
      const shared = memoryRecoveryStore();
      const { doc, saves } = session('file', shared);
      for (const value of [11, 12]) {
        expect(setB1(doc, value).ok).toBe(true);
        expect(await saves.recordRecovery()).toBeString();
      }
      const records = await shared.list();
      await shared.remove(records[discarded - 1]!);
      expect(setB1(doc, 13).ok).toBe(true);
      expect(await saves.recordRecovery()).toBeString();
      expect((await shared.list()).map((c) => c.revision)).toEqual([3 - discarded, 3]);
      expect(saves.work().prunedCopies).toBe(0);
      saves.close();
    }
  );

  test('a reused id does not authorize removal of a different owner’s copy', async () => {
    const shared = memoryRecoveryStore();
    const { doc, saves } = session('file', shared);
    expect(setB1(doc, 11).ok).toBe(true);
    expect(await saves.recordRecovery()).toBeString();
    const [original] = await shared.list();
    await shared.remove(original!);
    const other = { ...original!, owner: 'other', sequence: original!.sequence + 1 };
    await shared.put(other, plainWorkbook());
    expect((await saves.save()).ok).toBe(true);
    await settle();
    expect(await shared.list()).toEqual([other]);
    saves.close();
  });

  test.each(['owner', 'sequence'])('a replacement after the list keeps its %s', async (field) => {
    const shared = memoryRecoveryStore();
    let replaced: RecoveryCopy | undefined;
    const store: RecoveryStore = {
      ...shared,
      async remove(copy) {
        expect(await shared.remove(copy)).toBe(true);
        replaced = {
          ...copy,
          ...(field === 'owner' ? { owner: 'other' } : { sequence: copy.sequence + 1 }),
        };
        await shared.put(replaced, plainWorkbook());
        return shared.remove(copy);
      },
    };
    const { doc, saves } = session('file', store);
    expect(setB1(doc, 11).ok).toBe(true);
    expect(await saves.recordRecovery()).toBeString();
    expect((await saves.save()).ok).toBe(true);
    await settle();
    expect(replaced).toBeDefined();
    expect(await shared.list()).toEqual([replaced!]);
    expect(saves.work().prunedCopies).toBe(0);
    saves.close();
  });

  test('two sessions with one label never remove the copies of the other', async () => {
    const shared = memoryRecoveryStore();
    const first = session('workbook.1', shared);
    setB1(first.doc, 77);
    first.dest.external(plainWorkbook({ activeTab: 1 }));
    const conflict = await first.saves.save();
    const kept = conflict.ok ? null : conflict.recovery;
    expect(kept).toBeString();
    first.saves.close();
    // A second session with the same label writes copies, saves, and prunes its own.
    const second = session('workbook.1', shared);
    for (const v of [1, 2, 3]) {
      setB1(second.doc, v);
      await second.saves.recordRecovery();
    }
    expect((await second.saves.save()).ok).toBe(true);
    await settle();
    const left = await shared.list();
    expect(left.map((c) => c.id)).toEqual([kept!]);
    expect(left[0]).toMatchObject({ session: 'workbook.1', revision: 1, reason: 'conflict' });
    expect(await shared.get(left[0]!)).not.toBeNull();
    expect(second.saves.work().prunedCopies).toBe(3);
  });

  test('stale records of an earlier page, and records with no owner, stay', async () => {
    const stale: RecoveryCopy[] = [
      {
        id: 'workbook.1:1',
        session: 'workbook.1',
        sequence: 4,
        revision: 1,
        bytes: 3,
        reason: 'conflict',
      },
      {
        id: 'workbook.1:2',
        session: 'workbook.1',
        owner: 'workbook.1#old#1',
        sequence: 5,
        revision: 9,
        bytes: 3,
        reason: 'autosave',
      },
    ];
    const checked = checkedStore(stale);
    await checked.seed();
    const s = session('workbook.1', checked.store);
    for (const v of [1, 2, 3]) {
      setB1(s.doc, v);
      await s.saves.recordRecovery();
    }
    expect((await s.saves.save()).ok).toBe(true);
    await settle();
    const ids = (await checked.inner.list()).map((c) => c.id);
    expect(ids).toEqual(['workbook.1:1', 'workbook.1:2']);
    // Every new copy took an id and an owner that no record held, and a later sequence number.
    expect(checked.puts.length).toBe(3);
    for (const id of checked.puts) expect(stale.map((c) => c.id)).not.toContain(id);
  });

  test('an owner that the store already holds is never taken', async () => {
    const crypto = globalThis.crypto;
    const random = crypto.getRandomValues.bind(crypto);
    const fixed = '0'.repeat(32);
    try {
      Object.assign(crypto, { getRandomValues: <T extends Uint8Array>(a: T): T => a.fill(0) });
      // A restarted store holds a record for every owner that the page could allocate next.
      const seed: RecoveryCopy[] = Array.from({ length: 100 }, (_, i) => ({
        id: `stale:${i}`,
        session: 'tab',
        owner: `tab#${fixed}#${i}`,
        sequence: i + 1,
        revision: 1,
        bytes: 1,
        reason: 'autosave',
      }));
      const store = memoryRecoveryStore();
      for (const copy of seed) await store.put(copy, new Uint8Array(1));
      const s = session('tab', store);
      setB1(s.doc, 1);
      expect(await s.saves.recordRecovery()).toBeNull();
      expect(s.saves.work().recoveryFailures).toBe(1);
      expect((await store.list()).length).toBe(100);
    } finally {
      Object.assign(crypto, { getRandomValues: random });
    }
  });

  test('the reference store refuses a second put of one id', async () => {
    const store = memoryRecoveryStore();
    const copy: RecoveryCopy = {
      id: 'a',
      session: 's',
      sequence: 1,
      revision: 1,
      bytes: 1,
      reason: 'autosave',
    };
    await store.put(copy, new Uint8Array([1]));
    expect(store.put(copy, new Uint8Array([2]))).rejects.toThrow();
    expect(await store.get(copy)).toEqual(new Uint8Array([1]));
  });
});

describe('the policies of a session', () => {
  test('a store with no functions is refused when the session starts', () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    for (const store of [null, {}, { put: () => {} }])
      expect(() =>
        createWorkbookSaveSession({
          id: 'a',
          source: storeSource(doc).source,
          recovery: { store: store as unknown as RecoveryStore, maxCopies: 1, maxBytes: 1 },
        })
      ).toThrow(TypeError);
  });

  test('a change of the policy objects of the host after the start changes nothing', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const store = memoryRecoveryStore();
    const recovery = policy(store);
    const timer = manualSchedule();
    const autosave = { mode: 'recovery' as const, delayMs: 10, schedule: timer.schedule };
    const s = createWorkbookSaveSession({
      id: 'a',
      source: storeSource(doc).source,
      recovery,
      autosave,
    });
    Object.assign(recovery, { maxCopies: 0, maxBytes: 0, store: null });
    Object.assign(autosave, { mode: 'everywhere', schedule: null });
    setB1(doc, 1);
    timer.tick();
    await settle();
    await settle();
    expect((await store.list()).length).toBe(1);
    expect(s.state().autosave).toBe('on');
  });
});

describe('every path of a request releases its bytes', () => {
  test('a source that closes the session during the pin', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const dest = memoryDestination(null);
    const source: WorkbookSaveSource = {
      ...storeSource(doc).source,
      bytes: () => {
        s.close();
        return { bytes: plainWorkbook(), revision: 0 };
      },
    };
    const s = createWorkbookSaveSession({ id: 'a', source, destination: dest.destination });
    expect(await s.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(await s.saveCopy(memoryDestination(null).destination)).toEqual({
      ok: false,
      code: 'session-closed',
    });
    await settle();
    expect(s.work()).toMatchObject({ openHandles: 0, retainedBytes: 0 });
    expect(dest.writes).toBe(0);
  });

  test('a source that throws for a recovery copy counts a failure and pauses autosave', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const source: WorkbookSaveSource = {
      ...storeSource(doc).source,
      bytes: () => {
        throw new Error('offline');
      },
    };
    const s = createWorkbookSaveSession({
      id: 'a',
      source,
      recovery: policy(memoryRecoveryStore()),
      autosave: { mode: 'recovery', delayMs: 10, schedule: manualSchedule().schedule },
    });
    expect(await s.recordRecovery()).toBeNull();
    expect(s.work().recoveryFailures).toBe(1);
    expect(s.state().autosave).toBe('paused');
  });

  test('a source that refuses for a recovery copy is no failure', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const source: WorkbookSaveSource = {
      ...storeSource(doc).source,
      bytes: () => ({ refused: 'edit-open' }),
    };
    const s = createWorkbookSaveSession({
      id: 'a',
      source,
      recovery: policy(memoryRecoveryStore()),
      autosave: { mode: 'recovery', delayMs: 10, schedule: manualSchedule().schedule },
    });
    expect(await s.recordRecovery()).toBeNull();
    expect(s.work().recoveryFailures).toBe(0);
    expect(s.state().autosave).toBe('on');
  });
});
