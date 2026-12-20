// Stale recovery writes and the retention of recovery copies (change `workbook-everyday-editing`,
// task 1.2): a recovery write takes its place at the call, and one that a newer copy or save
// overtook writes nothing and gives no id; a cleanup that fails stops new copies and counts; and
// sequence numbers only grow, also after a prune to empty, across sessions of one store.

import { describe, expect, test } from 'bun:test';
import { strFromU8, unzipSync } from 'fflate';
import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  type RecoveryCopy,
  type RecoveryStore,
  type WorkbookDestination,
  type WorkbookSaveResult,
  type WorkbookSaveSource,
} from '../index.ts';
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

const b1 = (bytes: Uint8Array | null) =>
  bytes
    ? /<c r="B1"[^>]*><v>([^<]+)/.exec(
        strFromU8(unzipSync(bytes)['xl/worksheets/sheet1.xml']!)
      )?.[1]
    : null;

/** A session whose source holds the bytes of revision 1 until the test opens the gate. */
function delayedFirst(maxCopies = 1) {
  const original = plainWorkbook();
  const doc = new WorkbookDocumentStore(open(original));
  const dest = memoryDestination(original);
  const store = memoryRecoveryStore();
  const timer = manualSchedule();
  let open1: () => void = () => {};
  const gate = new Promise<void>((r) => (open1 = r));
  const base = storeSource(doc).source;
  const source: WorkbookSaveSource = {
    ...base,
    bytes: async (automatic, capture) => {
      // The bytes go to the session at once, through `capture`; the result comes later.
      const gated = doc.revision === 1;
      const pinned = await base.bytes(automatic, capture);
      if ('bytes' in pinned && pinned.bytes) capture(pinned.bytes);
      if (gated) await gate;
      return 'refused' in pinned ? pinned : { revision: pinned.revision };
    },
  };
  const s = createWorkbookSaveSession({
    id: 'trial',
    source,
    version: 'v1',
    destination: dest.destination,
    recovery: { store, maxCopies, maxBytes: 10_000_000 },
    autosave: { mode: 'recovery', delayMs: 5, schedule: timer.schedule },
  });
  return { doc, dest, store, timer, s, original, release: () => open1() };
}

describe('a recovery write that a newer one overtook', () => {
  test('never removes the newer conflict copy, and gives no id', async () => {
    const { doc, dest, store, s, original, release } = delayedFirst();
    expect(setB1(doc, 77).ok).toBe(true);
    const stale = s.recordRecovery();
    expect(setB1(doc, 88).ok).toBe(true);
    dest.external(original);
    const conflict = await s.save();
    const id = conflict.ok ? undefined : conflict.recovery;
    expect(b1(await savedRecoveryBytes(store, id!))).toBe('88');
    release();
    expect(await stale).toBeNull();
    await settle();
    const left = await store.list();
    expect(left.map((c) => c.id)).toEqual([id!]);
    expect(b1(await savedRecoveryBytes(store, id!))).toBe('88');
    // A skipped copy is no failure. Autosave pauses for the conflict only.
    expect(s.work().recoveryFailures).toBe(0);
  });

  test('writes nothing after a save of a newer state', async () => {
    const { doc, dest, store, s, release } = delayedFirst(3);
    expect(setB1(doc, 77).ok).toBe(true);
    const stale = s.recordRecovery();
    expect(setB1(doc, 88).ok).toBe(true);
    expect((await s.save()).ok).toBe(true);
    release();
    expect(await stale).toBeNull();
    await settle();
    expect(await store.list()).toEqual([]);
    expect(b1(dest.bytes)).toBe('88');
    // A skipped copy is no failure, and autosave goes on.
    expect(s.work().recoveryFailures).toBe(0);
    expect(s.state().autosave).toBe('on');
  });

  test('the later of two recovery calls is kept, whatever order the bytes arrive in', async () => {
    const { doc, store, s, release } = delayedFirst(3);
    expect(setB1(doc, 77).ok).toBe(true);
    const first = s.recordRecovery();
    expect(setB1(doc, 88).ok).toBe(true);
    const second = await s.recordRecovery();
    release();
    expect(await first).toBeNull();
    expect((await store.list()).map((c) => c.id)).toEqual([second!]);
  });
});

describe('a cleanup that fails', () => {
  test('counts a failure, pauses autosave, and adds no copy until a cleanup succeeds', async () => {
    const raw = memoryRecoveryStore();
    let failing = true;
    const store: RecoveryStore = {
      ...raw,
      remove: async (id) => {
        if (failing) throw new Error('offline remove');
        return raw.remove(id);
      },
    };
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const s = createWorkbookSaveSession({
      id: 'a',
      source: storeSource(doc).source,
      recovery: { store, maxCopies: 1, maxBytes: 10_000_000 },
    });
    for (const v of [1, 2, 3, 4]) {
      expect(setB1(doc, v).ok).toBe(true);
      await s.recordRecovery();
    }
    // One copy past the policy at most: the cleanup fails, and the next copies are refused.
    expect((await raw.list()).length).toBe(2);
    expect(s.work().recoveryFailures).toBe(3);
    failing = false;
    expect(setB1(doc, 5).ok).toBe(true);
    const id = await s.recordRecovery();
    expect((await raw.list()).map((c) => c.id)).toEqual([id!]);
    expect(b1(await savedRecoveryBytes(raw, id!))).toBe('5');
  });

  test('after a save, a cleanup that fails counts a failure and the save stays a success', async () => {
    const raw = memoryRecoveryStore();
    const store: RecoveryStore = {
      ...raw,
      remove: async () => {
        throw new Error('offline remove');
      },
    };
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const s = createWorkbookSaveSession({
      id: 'a',
      source: storeSource(doc).source,
      destination: memoryDestination(plainWorkbook()).destination,
      version: 'v1',
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    expect(setB1(doc, 1).ok).toBe(true);
    await s.recordRecovery();
    expect((await s.save()).ok).toBe(true);
    await settle();
    expect(s.work().recoveryFailures).toBe(1);
    expect((await raw.list()).length).toBe(1);
  });
});

describe('sequence numbers', () => {
  test('grow after a prune to empty, and across the sessions of one store', async () => {
    const store = memoryRecoveryStore();
    const session = () => {
      const doc = new WorkbookDocumentStore(open(plainWorkbook()));
      const s = createWorkbookSaveSession({
        id: 'same',
        source: storeSource(doc).source,
        destination: memoryDestination(plainWorkbook()).destination,
        version: 'v1',
        recovery: { store, maxCopies: 1, maxBytes: 10_000_000 },
      });
      return { doc, s };
    };
    const seen: number[] = [];
    const a = session();
    expect(setB1(a.doc, 1).ok).toBe(true);
    await a.s.recordRecovery();
    seen.push(...(await store.list()).map((c) => c.sequence));
    expect((await a.s.save()).ok).toBe(true);
    await settle();
    expect(await store.list()).toEqual([]);
    const b = session();
    for (const x of [a, b, a]) {
      expect(setB1(x.doc, seen.length + 10).ok).toBe(true);
      await x.s.recordRecovery();
      const listed = await store.list();
      seen.push(Math.max(...listed.map((c) => c.sequence)));
    }
    expect(seen).toEqual([...seen].sort((x, y) => x - y));
    expect(new Set(seen).size).toBe(seen.length);
  });

  test('the reference store refuses a copy that is not later than one it holds', async () => {
    const store = memoryRecoveryStore();
    const copy = (id: string, sequence: number): RecoveryCopy => ({
      id,
      session: 's',
      sequence,
      revision: 1,
      bytes: 1,
      reason: 'autosave',
    });
    await store.put(copy('a', 5), new Uint8Array([1]));
    expect(store.put(copy('b', 5), new Uint8Array([2]))).rejects.toThrow();
    expect(store.put(copy('c', 4), new Uint8Array([3]))).rejects.toThrow();
    await store.put(copy('d', 6), new Uint8Array([4]));
    expect((await store.list()).map((c) => c.id)).toEqual(['a', 'd']);
  });
});

describe('a cleanup after a save that fails', () => {
  test('pauses autosave, retries the removal first, and keeps manual saves', async () => {
    const raw = memoryRecoveryStore();
    let failing = true;
    let removes = 0;
    const store: RecoveryStore = {
      ...raw,
      remove: async (id) => {
        removes += 1;
        if (failing) throw new Error('fault');
        return raw.remove(id);
      },
    };
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const dest = memoryDestination(plainWorkbook());
    const timer = manualSchedule();
    const s = createWorkbookSaveSession({
      id: 'trial',
      source: storeSource(doc).source,
      version: 'v1',
      destination: dest.destination,
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
      autosave: { mode: 'recovery', delayMs: 5, schedule: timer.schedule },
    });
    expect(setB1(doc, 77).ok).toBe(true);
    const held = await s.recordRecovery();
    expect((await s.save()).ok).toBe(true);
    await settle();
    expect(s.work().recoveryFailures).toBe(1);
    expect(s.state().autosave).toBe('paused');
    // While the removal fails, a recovery write tries it again first, and adds no copy.
    expect(setB1(doc, 88).ok).toBe(true);
    expect(await s.recordRecovery()).toBeNull();
    expect((await raw.list()).map((c) => c.id)).toEqual([held!]);
    expect(removes).toBe(2);
    // A manual save still writes.
    expect((await s.save()).ok).toBe(true);
    await settle();
    expect(b1(dest.bytes)).toBe('88');
    // Once the store removes again, the copy that the save held goes, and autosave resumes.
    failing = false;
    expect(setB1(doc, 99).ok).toBe(true);
    s.resumeAutosave();
    timer.tick();
    await settle();
    await settle();
    const left = await raw.list();
    expect(left.length).toBe(1);
    expect(left[0]!.id).not.toBe(held!);
    expect(b1(await raw.get(left[0]!))).toBe('99');
  });

  test('an autosave copy that does not read as a workbook is not kept', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const store = memoryRecoveryStore();
    const source: WorkbookSaveSource = {
      ...storeSource(doc).source,
      bytes: () => ({ bytes: new Uint8Array([0x50, 0x4b, 1, 2]), revision: doc.revision }),
    };
    const s = createWorkbookSaveSession({
      id: 'a',
      source,
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
      autosave: { mode: 'recovery', delayMs: 5, schedule: manualSchedule().schedule },
    });
    expect(await s.recordRecovery()).toBeNull();
    expect(await store.list()).toEqual([]);
    expect(s.work().recoveryFailures).toBe(1);
    expect(s.state().autosave).toBe('paused');
  });
});

describe('inputs that the host changes after a call', () => {
  test.each([
    ['the session destination', 'destination'],
    ['a copy destination', 'copy'],
    ['the overwrite option', 'overwrite'],
    ['the save refusal', 'refusal'],
  ] as const)('%s is read once', async (_, input) => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const dest = memoryDestination(plainWorkbook());
    const other = memoryDestination(null);
    const given = { ...dest.destination };
    const options = {
      id: 'a',
      source: storeSource(doc).source,
      destination: given,
      version: 'v1',
      saveRefusal: null as 'signed-package' | null,
    };
    const s = createWorkbookSaveSession(options);
    expect(setB1(doc, 5).ok).toBe(true);
    let result: Promise<WorkbookSaveResult>;
    if (input === 'destination') {
      Object.assign(given, other.destination);
      result = s.save();
    } else if (input === 'copy') {
      const copy = memoryDestination(null);
      const target = { ...copy.destination };
      result = s.saveCopy(target);
      Object.assign(target, other.destination);
      expect((await result).ok).toBe(true);
      expect(copy.writes).toBe(1);
    } else if (input === 'overwrite') {
      const opts: { overwrite?: string } = {};
      result = s.save(opts);
      opts.overwrite = 'v1';
    } else {
      options.saveRefusal = 'signed-package';
      result = s.save();
    }
    expect((await result).ok).toBe(true);
    expect(other.writes).toBe(0);
    if (input !== 'copy') expect(dest.writes).toBe(1);
  });

  test('a destination with no functions is refused', async () => {
    const doc = new WorkbookDocumentStore(open(plainWorkbook()));
    const source = storeSource(doc).source;
    expect(() =>
      createWorkbookSaveSession({
        id: 'a',
        source,
        destination: {} as WorkbookDestination,
      })
    ).toThrow(TypeError);
    const s = createWorkbookSaveSession({ id: 'b', source });
    expect(await s.saveCopy({ version: async () => null } as WorkbookDestination)).toEqual({
      ok: false,
      code: 'bad-destination',
    });
    expect(await s.saveCopy(null as unknown as WorkbookDestination)).toEqual({
      ok: false,
      code: 'bad-destination',
    });
  });
});
