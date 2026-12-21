// The output check and the draft rule of the save session (change `workbook-everyday-editing`,
// task 1.2). A save writes, and an autosave keeps, only bytes that the editor opens again: a
// workbook part with a visible worksheet (`checkOutput`). A call while the source is busy, such
// as with an open cell edit, never joins an earlier request, and a request that the source
// refused is never joined.

import { describe, expect, test } from 'bun:test';
import {
  WorkbookDocumentStore,
  blankWorkbook,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  saveXlsx,
  type WorkbookSaveSource,
} from '../index.ts';
import { checkOutput } from '../file/openable-output.ts';
import { plainWorkbook, unopenableVariants } from './file-variants.ts';
import { manualSchedule, memoryDestination, open, setB1, settle } from './save-session-fixtures.ts';

const variants = Object.entries(unopenableVariants());

/** A source that gives `bytes` for revision 1, and calls `tick` on a change. */
function fixedSource(bytes: Uint8Array) {
  const s = {
    tick: () => {},
    source: {
      revision: () => 1,
      bytes: () => ({ bytes, revision: 1 }),
      busy: () => false,
      subscribe: (listener: () => void) => {
        s.tick = listener;
        return () => {};
      },
    } satisfies WorkbookSaveSource,
  };
  return s;
}

describe('output that the editor opens', () => {
  test('a workbook with a visible worksheet passes', () => {
    const blank = blankWorkbook('Sheet1');
    if (!blank.ok) throw new Error(blank.code);
    expect(checkOutput(plainWorkbook()).ok).toBe(true);
    expect(checkOutput(blank.bytes).ok).toBe(true);
    expect(checkOutput(new Uint8Array([0x50, 0x4b, 1, 2]))).toMatchObject({ ok: false });
  });

  test.each(variants)('%s does not pass', (_, bytes) => {
    expect(checkOutput(bytes)).toMatchObject({ ok: false });
  });

  test.each(variants)('a save of %s writes nothing', async (_, bytes) => {
    const dest = memoryDestination(null);
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: fixedSource(bytes).source,
      destination: dest.destination,
    });
    expect(await session.save()).toMatchObject({ ok: false, code: 'output-unreadable' });
    expect([dest.writes, dest.bytes]).toEqual([0, null]);
  });

  test.each(variants)('an autosave copy of %s is not kept', async (_, bytes) => {
    const timer = manualSchedule();
    const store = memoryRecoveryStore();
    const src = fixedSource(bytes);
    const session = createWorkbookSaveSession({
      id: 'tab',
      source: src.source,
      recovery: { store, maxCopies: 3, maxBytes: 10_000_000 },
      autosave: { mode: 'recovery', delayMs: 5, schedule: timer.schedule },
    });
    src.tick();
    timer.tick();
    await settle();
    await settle();
    expect(await store.list()).toEqual([]);
    expect(session.work().recoveryFailures).toBe(1);
    expect(session.state().autosave).toBe('paused');
  });
});

describe('a save while the source is busy', () => {
  /** A source over a store with a draft flag: busy, and refused with `edit-open`, while set. */
  function draftSetup() {
    const store = new WorkbookDocumentStore(open(plainWorkbook()));
    const flags = { draft: false };
    const source: WorkbookSaveSource = {
      revision: () => store.revision,
      bytes: () =>
        flags.draft
          ? { refused: 'edit-open' }
          : { bytes: saveXlsx(store.package), revision: store.revision },
      busy: () => flags.draft,
      subscribe: (listener) => store.subscribe(() => listener()),
    };
    const dest = memoryDestination(plainWorkbook());
    const session = createWorkbookSaveSession({
      id: 'tab',
      source,
      destination: dest.destination,
      version: 'v1',
    });
    return { store, flags, dest, session };
  }

  test('does not join a save that runs, and gives edit-open', async () => {
    const { store, flags, dest, session } = draftSetup();
    setB1(store, 77);
    dest.hold = true;
    const first = session.save();
    await settle();
    flags.draft = true;
    const second = session.save();
    expect(second).not.toBe(first);
    dest.release();
    expect(await first).toMatchObject({ ok: true, revision: 1 });
    expect(await second).toEqual({ ok: false, code: 'edit-open' });
    expect(dest.writes).toBe(1);
  });

  test('a save after the draft closed does not take the refusal of an earlier one', async () => {
    const { store, flags, dest, session } = draftSetup();
    setB1(store, 77);
    flags.draft = true;
    const refused = session.save();
    flags.draft = false;
    const next = session.save();
    expect(next).not.toBe(refused);
    expect(await refused).toEqual({ ok: false, code: 'edit-open' });
    expect(await next).toMatchObject({ ok: true, revision: 1 });
    expect(dest.writes).toBe(1);
  });

  test('two calls with no draft still join', async () => {
    const { store, dest, session } = draftSetup();
    setB1(store, 77);
    dest.hold = true;
    const first = session.save();
    const second = session.save();
    expect(second).toBe(first);
    await settle();
    dest.release();
    expect(await first).toMatchObject({ ok: true });
    expect(dest.writes).toBe(1);
  });
});
