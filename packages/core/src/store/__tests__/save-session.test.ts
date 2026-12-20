// The save session (change `workbook-everyday-editing`, task 1.2, work check `file.reopen`):
// no-op and edited copies reopen intact; a conflict or a failed write keeps the old destination
// bytes, every edit, and a recovery copy; recovery copies stay bounded and restore only by an
// explicit call; autosave is off unless the host turns it on and pauses after a failure; and a
// settled session holds no staged buffer.

import { describe, expect, test } from 'bun:test';
import {
  WorkbookDocumentStore,
  changedParts,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  packageFingerprints,
  saveXlsx,
  type RecoveryStore,
  type WorkbookSaveSource,
  type WorkbookSourceRefusal,
} from '../index.ts';
import { saveWorkProblems, type WorkbookSaveWork } from '../file/save-session.ts';
import { plainWorkbook } from './file-variants.ts';
import {
  savedRecoveryBytes,
  manualSchedule,
  memoryDestination,
  open,
  setB1,
  settle,
  setup,
  storeSource,
} from './save-session-fixtures.ts';

describe('no-op and edited copies', () => {
  test('a no-op save writes an intact copy: same parts, same fingerprints', async () => {
    const { original, dest, session } = setup();
    const r = await session.save();
    expect(r.ok).toBe(true);
    const before = open(original);
    const after = open(dest.bytes!);
    expect(packageFingerprints(after)).toEqual(packageFingerprints(before));
    expect(session.state()).toMatchObject({ savedRevision: 0, version: 'v2', conflict: false });
  });

  test('an edited copy changes only the touched parts and reopens with the edit', async () => {
    const { original, store, dest, session } = setup();
    expect(setB1(store, 99).ok).toBe(true);
    const r = await session.save();
    expect(r).toMatchObject({ ok: true, revision: 1 });
    const before = open(original);
    const after = open(dest.bytes!);
    const a = packageFingerprints(before);
    const b = packageFingerprints(after);
    const differ = [...b.keys()].filter((name) => a.get(name) !== b.get(name));
    expect(differ).toEqual(
      changedParts(before, store.package).filter((n) => a.get(n) !== b.get(n))
    );
    expect(differ).toContain('/xl/worksheets/sheet1.xml');
    expect(differ).not.toContain('/xl/styles.xml');
    const reopened = new WorkbookDocumentStore(after);
    expect(packageFingerprints(reopened.package)).toEqual(packageFingerprints(store.package));
  });

  test('undo, redo, save a copy, and reopen', async () => {
    const { store, session, dest } = setup();
    setB1(store, 5);
    store.undo();
    store.redo();
    const copy = memoryDestination(null);
    const r = await session.saveCopy(copy.destination);
    expect(r.ok).toBe(true);
    // The copy leaves the session's own destination and saved revision as they were.
    expect(dest.writes).toBe(0);
    expect(session.state().savedRevision).toBe(0);
    expect(packageFingerprints(open(copy.bytes!))).toEqual(
      packageFingerprints(open(saveXlsx(store.package)))
    );
  });

  test('a copy during a running save waits for it, and writes its own bytes', async () => {
    const { store, dest, session } = setup();
    setB1(store, 6);
    dest.hold = true;
    const saving = session.save();
    const copy = memoryDestination(null);
    const copying = session.saveCopy(copy.destination);
    await settle();
    expect(copy.writes).toBe(0);
    dest.release();
    expect((await saving).ok).toBe(true);
    expect((await copying).ok).toBe(true);
    expect(copy.writes).toBe(1);
    expect(dest.writes).toBe(1);
    expect(session.work()).toMatchObject({ staged: 2, writes: 2, openHandles: 0 });
  });

  test('a copy to a destination that holds bytes is a conflict', async () => {
    const { session } = setup();
    const taken = memoryDestination(plainWorkbook());
    const r = await session.saveCopy(taken.destination);
    expect(r).toMatchObject({ ok: false, code: 'save-conflict' });
    expect(taken.writes).toBe(0);
  });
});

describe('conflicts and failures', () => {
  test('a destination that another writer changed refuses the save and keeps everything', async () => {
    const { store, dest, session, recovery } = setup({ recovery: true });
    setB1(store, 7);
    const theirs = plainWorkbook({ activeTab: 1 });
    dest.external(theirs);
    const r = await session.save();
    expect(r).toMatchObject({ ok: false, code: 'save-conflict' });
    const id = r.ok ? null : r.recovery;
    expect(id).toStartWith('tab-1#');
    expect(dest.bytes).toBe(theirs);
    expect(store.revision).toBe(1);
    expect(store.canUndo).toBe(true);
    expect(session.state()).toMatchObject({ conflict: true, savedRevision: 0 });
    const kept = await savedRecoveryBytes(recovery, id!);
    expect(packageFingerprints(open(kept!))).toEqual(packageFingerprints(store.package));
  });

  test('only an explicit overwrite of the reported version replaces a changed destination', async () => {
    const { store, dest, session } = setup();
    setB1(store, 7);
    dest.external(plainWorkbook({ activeTab: 1 }));
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-conflict', version: 'v2' });
    expect(session.state().conflictVersion).toBe('v2');
    // A boolean from an untyped caller, or another version, names no reported version.
    for (const overwrite of [true, 'v1', 'v3', ''])
      expect(await session.save({ overwrite: overwrite as string })).toEqual({
        ok: false,
        code: 'overwrite-refused',
      });
    expect(dest.writes).toBe(0);
    const r = await session.save({ overwrite: 'v2' });
    expect(r).toMatchObject({ ok: true, revision: 1 });
    expect(session.state().conflict).toBe(false);
    expect(packageFingerprints(open(dest.bytes!))).toEqual(packageFingerprints(store.package));
  });

  test('a write that the destination refuses as a conflict is a conflict', async () => {
    const { dest, session } = setup();
    dest.fail = 'conflict';
    expect(await session.save()).toMatchObject({ ok: false, code: 'save-conflict' });
  });

  test.each(['failed', 'throw'] as const)(
    'a failed write (%s) keeps the old bytes, the edits, and a recovery copy',
    async (fault) => {
      const { original, store, dest, session, recovery } = setup({ recovery: true });
      setB1(store, 8);
      dest.fail = fault;
      const r = await session.save();
      expect(r).toMatchObject({ ok: false, code: 'save-failed' });
      expect(dest.bytes).toBe(original);
      expect(store.revision).toBe(1);
      expect(session.state().savedRevision).toBe(0);
      expect((await recovery.list()).map((c) => c.reason)).toEqual(['failed-save']);
      // The session holds no staged buffer after the failure.
      expect(session.work()).toMatchObject({ openHandles: 0, retainedBytes: 0, failures: 1 });
      expect(saveWorkProblems(session.work(), session.state().saving)).toEqual([]);
    }
  );

  test('bytes that do not read again are never written', async () => {
    const { src, dest, session } = setup();
    src.corrupt = true;
    expect(await session.save()).toMatchObject({ ok: false, code: 'output-unreadable' });
    expect(dest.writes).toBe(0);
    expect(session.work().openHandles).toBe(0);
  });

  test('a signed package refuses a save over its source, and takes a copy', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const dest = memoryDestination(plainWorkbook());
    const session = createWorkbookSaveSession({
      id: 's',
      source: storeSource(store).source,
      destination: dest.destination,
      version: 'v1',
      saveRefusal: 'signed-package',
    });
    expect(await session.save()).toEqual({ ok: false, code: 'signed-package' });
    expect(await session.save({ overwrite: 'v1' })).toEqual({ ok: false, code: 'signed-package' });
    expect((await session.saveCopy(memoryDestination(null).destination)).ok).toBe(true);
    expect(dest.writes).toBe(0);
  });

  test('without a destination, only a copy writes', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const session = createWorkbookSaveSession({
      id: 'n',
      source: storeSource(store).source,
      savedRevision: null,
    });
    expect(await session.save()).toEqual({ ok: false, code: 'no-destination' });
    expect(session.state().savedRevision).toBeNull();
  });
});

describe('work of the file step (file.reopen)', () => {
  test('counts validated parts, output bytes, and the staged buffer during a write', async () => {
    const { store, dest, session } = setup();
    setB1(store, 3);
    dest.hold = true;
    const saving = session.save();
    // A second call during the save joins it: one stage, one write.
    const joined = session.save();
    await settle();
    expect(session.state().saving).toBe(true);
    const during = session.work();
    expect(during.openHandles).toBe(1);
    expect(during.retainedBytes).toBeGreaterThan(0);
    // A running save is not an abandoned buffer.
    expect(saveWorkProblems(during, true)).toEqual([]);
    dest.release();
    const [a, b] = await Promise.all([saving, joined]);
    expect(a).toEqual(b);
    const after = session.work();
    const parts = open(dest.bytes!).parts.size;
    expect(after).toMatchObject({
      staged: 1,
      writes: 1,
      validatedParts: parts,
      outputBytes: dest.bytes!.length,
      openHandles: 0,
      retainedBytes: 0,
    });
    expect(saveWorkProblems(after, session.state().saving)).toEqual([]);
  });

  test('the check finds an abandoned buffer after a failed write in a modified report', () => {
    const settled: WorkbookSaveWork = {
      staged: 1,
      validatedParts: 9,
      outputBytes: 0,
      writes: 0,
      conflicts: 0,
      failures: 1,
      openHandles: 0,
      recoveryHandles: 0,
      retainedBytes: 0,
      recoveryCopies: 0,
      recoveryBytes: 0,
      recoveryFailures: 0,
      prunedCopies: 0,
    };
    expect(saveWorkProblems(settled, false)).toEqual([]);
    expect(saveWorkProblems({ ...settled, openHandles: 1, retainedBytes: 4096 }, false)).toEqual([
      'abandoned-save-buffer',
    ]);
    // A recovery copy that runs holds its buffer with no save running: no problem, while bounded.
    const recovering = { ...settled, openHandles: 1, recoveryHandles: 1, retainedBytes: 4096 };
    expect(saveWorkProblems(recovering, false)).toEqual([]);
    expect(saveWorkProblems({ ...recovering, openHandles: 2 }, false)).toEqual([
      'abandoned-save-buffer',
    ]);
    expect(saveWorkProblems({ ...recovering, openHandles: 9, recoveryHandles: 9 }, false)).toEqual([
      'unbounded-recovery',
    ]);
    expect(saveWorkProblems({ ...settled, writes: 1, validatedParts: 0 }, false)).toEqual([
      'unvalidated-write',
    ]);
  });
});

describe('recovery copies', () => {
  test('retention keeps the newest copies within the count', async () => {
    const { store, session, recovery } = setup({ recovery: true, maxCopies: 2 });
    for (const v of [1, 2, 3]) {
      setB1(store, v);
      await session.recordRecovery();
    }
    expect((await recovery.list()).map((c) => [c.session, c.revision])).toEqual([
      ['tab-1', 2],
      ['tab-1', 3],
    ]);
    expect(session.work()).toMatchObject({ recoveryCopies: 3, prunedCopies: 1 });
  });

  test('retention keeps no copy larger than the byte limit', async () => {
    const { session, recovery } = setup({ recovery: true, maxBytes: 100 });
    expect(await session.recordRecovery()).toBeNull();
    expect(await recovery.list()).toEqual([]);
  });

  test('a save removes the copies that it holds, and leaves those of other sessions', async () => {
    const { store, session, recovery } = setup({ recovery: true });
    await recovery.put(
      { id: 'other:1', session: 'other', sequence: 1, revision: 0, bytes: 3, reason: 'autosave' },
      new Uint8Array(3)
    );
    setB1(store, 4);
    await session.recordRecovery();
    expect((await session.save()).ok).toBe(true);
    expect((await recovery.list()).map((c) => c.id)).toEqual(['other:1']);
  });

  test('a copy reads back as the workbook of its revision', async () => {
    const { store, session, recovery } = setup({ recovery: true });
    setB1(store, 11);
    const id = await session.recordRecovery();
    const copy = open((await savedRecoveryBytes(recovery, id!))!);
    expect(packageFingerprints(copy)).toEqual(packageFingerprints(store.package));
  });
});

describe('autosave', () => {
  test('is off unless the host turns it on', async () => {
    const { store, src, session } = setup({ recovery: true });
    setB1(store, 1);
    await settle();
    expect(session.state().autosave).toBe('off');
    expect(src.requests).toBe(0);
  });

  test('needs a recovery policy and a valid delay', () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const source = storeSource(store).source;
    const schedule = manualSchedule().schedule;
    expect(() =>
      createWorkbookSaveSession({
        id: 'a',
        source,
        autosave: { mode: 'recovery', delayMs: 10, schedule },
      })
    ).toThrow(TypeError);
    const recovery = { store: memoryRecoveryStore(), maxCopies: 0, maxBytes: 1 };
    expect(() => createWorkbookSaveSession({ id: 'a', source, recovery })).toThrow(TypeError);
    expect(() => createWorkbookSaveSession({ id: '', source })).toThrow(TypeError);
  });

  function autosaved(mode: 'recovery' | 'destination') {
    const original = plainWorkbook();
    const store = new WorkbookDocumentStore(open(original));
    const src = storeSource(store);
    const dest = memoryDestination(original);
    const recovery = memoryRecoveryStore();
    const timer = manualSchedule();
    const session = createWorkbookSaveSession({
      id: 'auto',
      source: src.source,
      destination: dest.destination,
      version: 'v1',
      recovery: { store: recovery, maxCopies: 5, maxBytes: 10_000_000 },
      autosave: { mode, delayMs: 500, schedule: timer.schedule },
    });
    return { store, src, dest, recovery, timer, session };
  }

  test('recovery mode writes a copy after an edit, never to the destination', async () => {
    const { store, dest, recovery, timer, session } = autosaved('recovery');
    expect(session.state().autosave).toBe('on');
    setB1(store, 1);
    setB1(store, 2);
    // Each edit moves the one pending run.
    expect(timer.armed).toBe(2);
    timer.tick();
    await settle();
    expect((await recovery.list()).map((c) => [c.revision, c.reason])).toEqual([[2, 'autosave']]);
    expect(dest.writes).toBe(0);
    // Nothing new: no second copy.
    timer.tick();
    await settle();
    expect((await recovery.list()).length).toBe(1);
  });

  test('waits while the source is busy, such as during an open cell edit', async () => {
    const { store, src, recovery, timer } = autosaved('recovery');
    setB1(store, 1);
    src.busy = true;
    timer.tick();
    await settle();
    expect(src.requests).toBe(0);
    expect(timer.pending).not.toBeNull();
    src.busy = false;
    timer.tick();
    await settle();
    expect((await recovery.list()).length).toBe(1);
  });

  test('destination mode saves, pauses after a disconnect, and never forks', async () => {
    const { store, dest, recovery, timer, session } = autosaved('destination');
    setB1(store, 1);
    timer.tick();
    await settle();
    await settle();
    expect(dest.writes).toBe(1);
    expect(session.state().savedRevision).toBe(1);
    dest.fail = 'throw';
    setB1(store, 2);
    timer.tick();
    await settle();
    await settle();
    expect(session.state().autosave).toBe('paused');
    // The edit stays in the workbook; nothing went to another destination.
    expect(dest.writes).toBe(1);
    expect(store.revision).toBe(2);
    setB1(store, 3);
    expect(timer.pending).toBeNull();
    dest.fail = false;
    session.resumeAutosave();
    timer.tick();
    await settle();
    await settle();
    expect(dest.writes).toBe(2);
    expect(session.state()).toMatchObject({ autosave: 'on', savedRevision: 3 });
    expect((await recovery.list()).length).toBe(0);
  });

  test('a conflict pauses autosave until the user resolves it', async () => {
    const { store, dest, timer, session } = autosaved('destination');
    dest.external(plainWorkbook({ activeTab: 1 }));
    setB1(store, 1);
    timer.tick();
    await settle();
    await settle();
    expect(session.state()).toMatchObject({ autosave: 'paused', conflict: true });
    expect(dest.writes).toBe(0);
  });

  test('close stops autosave and refuses later saves', async () => {
    const { store, timer, session } = autosaved('recovery');
    session.close();
    setB1(store, 1);
    expect(timer.pending).toBeNull();
    expect(await session.save()).toEqual({ ok: false, code: 'session-closed' });
    expect(session.state().closed).toBe(true);
  });
});

interface RefusingSource {
  refused: WorkbookSourceRefusal | null;
  requests: number;
  readonly source: WorkbookSaveSource;
}

/** A source that gives `refused` instead of bytes while it is set. */
function refusingSource(store: WorkbookDocumentStore): RefusingSource {
  const s: RefusingSource = {
    refused: null,
    requests: 0,
    source: {
      revision: () => store.revision,
      bytes: () => {
        s.requests += 1;
        if (s.refused) return { refused: s.refused };
        return { bytes: saveXlsx(store.package), revision: store.revision };
      },
      busy: () => false,
      subscribe: (listener: () => void) => store.subscribe(() => listener()),
    },
  };
  return s;
}

/** A recovery store whose writes, lists or removes throw while the flag is set. */
function faultyRecovery() {
  const inner = memoryRecoveryStore();
  const f = {
    failPut: false,
    failList: false,
    failRemove: false,
    inner,
    store: {
      put: async (copy, bytes) => {
        if (f.failPut) throw new Error('quota');
        return inner.put(copy, bytes);
      },
      list: async () => {
        if (f.failList) throw new Error('storage down');
        return inner.list();
      },
      get: (id) => inner.get(id),
      remove: async (id) => {
        if (f.failRemove) throw new Error('storage down');
        return inner.remove(id);
      },
    } satisfies RecoveryStore,
  };
  return f;
}

describe('a new document (fresh destination)', () => {
  function fresh(initial: Uint8Array | null) {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const src = storeSource(store);
    const dest = memoryDestination(initial);
    const session = createWorkbookSaveSession({
      id: 'new',
      source: src.source,
      destination: dest.destination,
      fresh: true,
      // Ignored for a fresh session: a host cannot opt a new document into an overwrite.
      version: 'v1',
    });
    return { store, dest, session, initial };
  }

  test('a destination that holds bytes is a conflict, and an overwrite is refused', async () => {
    const { dest, session, initial } = fresh(plainWorkbook({ activeTab: 1 }));
    expect(session.state()).toMatchObject({ savedRevision: null, version: null });
    const conflict = await session.save();
    expect(conflict).toMatchObject({ ok: false, code: 'save-conflict', version: 'v1' });
    // Even the reported version: a new document never replaces bytes that it did not write.
    expect(await session.save({ overwrite: 'v1' })).toEqual({
      ok: false,
      code: 'overwrite-refused',
    });
    expect([dest.writes, dest.bytes]).toEqual([0, initial]);
  });

  test('an empty destination takes the first save, and later saves expect its version', async () => {
    const { store, dest, session } = fresh(null);
    expect((await session.save()).ok).toBe(true);
    setB1(store, 4);
    dest.external(plainWorkbook({ activeTab: 1 }));
    const conflict = await session.save();
    expect(conflict).toMatchObject({ ok: false, code: 'save-conflict', version: 'v2' });
    // After the first save, the overwrite is the user's own choice again.
    expect((await session.save({ overwrite: 'v2' })).ok).toBe(true);
    expect(dest.writes).toBe(2);
  });
});

describe('failure controls', () => {
  test.each(['edit-open', 'document-changed', 'file-opening', 'not-ready'] as const)(
    'a source refusal (%s) reaches the result and writes nothing',
    async (code) => {
      const store = new WorkbookDocumentStore(open(plainWorkbook()));
      const src = refusingSource(store);
      const dest = memoryDestination(plainWorkbook());
      const recovery = memoryRecoveryStore();
      const session = createWorkbookSaveSession({
        id: 'r',
        source: src.source,
        destination: dest.destination,
        version: 'v1',
        recovery: { store: recovery, maxCopies: 3, maxBytes: 10_000_000 },
      });
      setB1(store, 1);
      src.refused = code;
      expect(await session.save()).toMatchObject({ ok: false, code });
      expect(await session.saveCopy(memoryDestination(null).destination)).toMatchObject({
        ok: false,
        code,
      });
      expect(await session.recordRecovery()).toBeNull();
      expect([dest.writes, (await recovery.list()).length]).toEqual([0, 0]);
      expect(session.state().savedRevision).toBe(0);
      expect(saveWorkProblems(session.work(), false)).toEqual([]);
    }
  );

  test('a failing recovery store never changes the outcome of a save', async () => {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const src = storeSource(store);
    const dest = memoryDestination(plainWorkbook());
    const rec = faultyRecovery();
    const session = createWorkbookSaveSession({
      id: 'f',
      source: src.source,
      destination: dest.destination,
      version: 'v1',
      recovery: { store: rec.store, maxCopies: 3, maxBytes: 10_000_000 },
    });
    setB1(store, 1);
    rec.failPut = true;
    dest.external(plainWorkbook({ activeTab: 1 }));
    const conflict = await session.save();
    expect(conflict).toMatchObject({ ok: false, code: 'save-conflict' });
    expect(conflict.ok === false && conflict.recovery).toBeFalsy();
    // A save that writes stays a success when the cleanup of copies fails after it.
    rec.failPut = false;
    expect(await session.recordRecovery()).not.toBeNull();
    rec.failList = true;
    rec.failRemove = true;
    const saved = await session.save({ overwrite: 'v2' });
    expect(saved.ok).toBe(true);
    expect(session.state()).toMatchObject({ savedRevision: store.revision, conflict: false });
    expect(saveWorkProblems(session.work(), false)).toEqual([]);
  });

  test('recovery writes at the same time take distinct sequence numbers', async () => {
    const { store, recovery, session } = setup({ recovery: true, maxCopies: 5 });
    setB1(store, 1);
    const a = session.recordRecovery();
    setB1(store, 2);
    const b = session.recordRecovery();
    setB1(store, 3);
    const c = session.recordRecovery();
    const ids = await Promise.all([a, b, c]);
    expect(ids.every((id) => id !== null)).toBe(true);
    const copies = await recovery.list();
    const sequences = copies.map((x) => x.sequence).sort((x, y) => x - y);
    expect(sequences).toEqual([1, 2, 3]);
    expect(copies.map((x) => x.revision).sort((x, y) => x - y)).toEqual([1, 2, 3]);
  });

  test('a state listener that saves joins the running save', async () => {
    const { store, dest, session } = setup();
    setB1(store, 1);
    const joined: Promise<unknown>[] = [];
    const off = session.subscribe(() => {
      if (session.state().saving && joined.length < 3) joined.push(session.save());
    });
    const first = await session.save();
    const rest = await Promise.all(joined);
    off();
    expect(first.ok).toBe(true);
    expect(rest.length).toBeGreaterThan(0);
    expect(rest.every((r) => (r as { ok: boolean }).ok)).toBe(true);
    expect(dest.writes).toBe(1);
  });

  test('a failed autosave leaves no unhandled rejection', async () => {
    const rejections: unknown[] = [];
    const onRejection = (reason: unknown) => rejections.push(reason);
    process.on('unhandledRejection', onRejection);
    try {
      const store = new WorkbookDocumentStore(open(plainWorkbook()));
      const src = storeSource(store);
      const timer = manualSchedule();
      const rec = faultyRecovery();
      const throwing: WorkbookSaveSource = {
        ...src.source,
        bytes: () => {
          throw new Error('serializer fault');
        },
      };
      const dest = memoryDestination(plainWorkbook());
      dest.fail = 'throw';
      for (const [mode, source] of [
        ['recovery', throwing],
        ['recovery', src.source],
        ['destination', throwing],
        ['destination', src.source],
      ] as const) {
        rec.failPut = true;
        const session = createWorkbookSaveSession({
          id: `auto-${mode}`,
          source,
          destination: dest.destination,
          version: 'v1',
          recovery: { store: rec.store, maxCopies: 3, maxBytes: 10_000_000 },
          autosave: { mode, delayMs: 10, schedule: timer.schedule },
        });
        setB1(store, store.revision + 1);
        timer.tick();
        await settle();
        await settle();
        session.close();
      }
      expect(rejections).toEqual([]);
      expect(dest.writes).toBe(0);
    } finally {
      process.off('unhandledRejection', onRejection);
    }
  });
});
