// The save session part of the `files` checks: a save source over a counter, a destination in
// memory, and the scenario of the save source listener and of the close route. Each fault hook
// of the destination (`fail`, `hold`) and of the source is set up before the session starts,
// in functions that the session takes at its start: no check replaces a method of a target
// that a session holds.

import { createHash } from 'node:crypto';
import {
  createWorkbookSaveSession,
  memoryRecoveryStore,
  type DestinationWrite,
  type WorkbookDestination,
  type WorkbookSaveSource,
} from '../../../../packages/core/src/store/file/save-session.ts';
import { plainBook } from './fixtures.ts';
import { recordedSchedule } from './spies.ts';

/** The harness faults of a scenario. */
export interface Faults {
  readonly leakEditorListener?: boolean;
  readonly skipListenerCommit?: boolean;
  readonly skipListenerDestroy?: boolean;
  readonly leakStoreListener?: boolean;
  readonly duplicateSessionListener?: boolean;
  readonly deafSource?: boolean;
  readonly leakSourceListener?: boolean;
  /** The source breaks its contract: a deferred result holds the bytes. */
  readonly deferredBytes?: boolean;
}

/** The observations of one scenario, by check ID. */
export type Observed = Record<string, unknown>;

/** A destination in memory: version `v<n>`, `null` while it holds no bytes. */
export function memoryDestination(initial: Uint8Array | null) {
  let version = initial ? 1 : 0;
  let held = initial;
  let gate: Promise<void> | null = null;
  const d = {
    writes: 0,
    fail: false,
    /** The bytes that the destination holds now. */
    get bytes() {
      return held;
    },
    /** Hold each write until `release` runs. */
    hold() {
      let release!: () => void;
      gate = new Promise<void>((r) => (release = r));
      return release;
    },
    destination: {
      version: async () => (held ? `v${version}` : null),
      write: async (bytes: Uint8Array, expected: string | null): Promise<DestinationWrite> => {
        if (gate) await gate;
        if ((held ? `v${version}` : null) !== expected) return { ok: false, reason: 'conflict' };
        if (d.fail) return { ok: false, reason: 'failed' };
        d.writes += 1;
        held = bytes.slice();
        version += 1;
        return { ok: true, version: `v${version}` };
      },
    } satisfies WorkbookDestination,
  };
  return d;
}

// ------------------------------------------------------------------ save session

export const SAVE_SCENARIO = 'save-session';

/**
 * A save source over a counter: `emit` is one content change. In the `sync` form, `bytes` gives
 * its bytes in a synchronous result. In the `capture` form, it gives them through `capture`, then
 * reuses its array (fills it with zeros) before its deferred result resolves, as a source that
 * owns one buffer can (`WorkbookSaveSource.bytes`).
 */
interface CounterSource {
  readonly live: number;
  emit(): void;
  readonly source: WorkbookSaveSource;
}

function counterSource(f: Faults, form: 'sync' | 'capture'): CounterSource {
  const listeners = new Set<() => void>();
  let live = 0;
  let rev = 0;
  const source: WorkbookSaveSource = {
    revision: () => rev,
    bytes: (_automatic, capture) => {
      const revision = rev;
      const bytes = plainBook(revision);
      if (f.deferredBytes) return Promise.resolve({ bytes, revision });
      if (form === 'sync') return { bytes, revision };
      capture(bytes);
      bytes.fill(0);
      return Promise.resolve({ revision });
    },
    busy: () => false,
    subscribe(listener) {
      if (!f.deafSource) listeners.add(listener);
      live += 1;
      let done = false;
      return () => {
        if (done || f.leakSourceListener) return;
        done = true;
        live -= 1;
        listeners.delete(listener);
      };
    },
  };
  return {
    get live() {
      return live;
    },
    emit() {
      rev += 1;
      for (const l of [...listeners]) l();
    },
    source,
  };
}

const settle = async () => {
  for (let i = 0; i < 8; i += 1) await Promise.resolve();
  await new Promise((r) => setTimeout(r, 0));
};

export async function saveScenario(f: Faults): Promise<Observed> {
  const out: Observed = {};
  {
    const src = counterSource(f, 'sync');
    const timer = recordedSchedule();
    const dest = memoryDestination(null);
    const saves = createWorkbookSaveSession({
      id: 'files',
      source: src.source,
      destination: dest.destination,
      fresh: true,
      baseRevision: 0,
      recovery: { store: memoryRecoveryStore(), maxCopies: 4, maxBytes: 1 << 20 },
      autosave: { mode: 'destination', delayMs: 60_000, schedule: timer.schedule },
    });
    let arms = timer.arms;
    src.emit();
    out['files.save-source.active'] = {
      live: src.live,
      arms: timer.arms - arms,
      autosave: saves.state().autosave,
    };
    // A failed automatic write pauses autosave: a change then arms nothing.
    dest.fail = true;
    const tick = timer.last;
    tick?.();
    await settle();
    arms = timer.arms;
    src.emit();
    out['files.save-source.inactive'] = {
      ran: tick !== null,
      live: src.live,
      arms: timer.arms - arms,
      autosave: saves.state().autosave,
      writes: dest.writes,
    };
    dest.fail = false;
    arms = timer.arms;
    saves.resumeAutosave();
    src.emit();
    out['files.save-source.reopened'] = {
      live: src.live,
      arms: timer.arms - arms,
      autosave: saves.state().autosave,
    };
    const cancels = timer.cancels;
    saves.close();
    arms = timer.arms;
    src.emit();
    out['files.save-source.disposed'] = {
      live: src.live,
      arms: timer.arms - arms,
      cancels: timer.cancels - cancels,
      closed: saves.state().closed,
    };
  }
  {
    // Close with one running save and one that waits: the running one settles and writes the
    // bytes that it captured, though the source reused its array; the other never writes. After
    // both settle, the session holds no bytes.
    const src = counterSource(f, 'capture');
    const timer = recordedSchedule();
    const dest = memoryDestination(null);
    const saves = createWorkbookSaveSession({
      id: 'files-close',
      source: src.source,
      destination: dest.destination,
      fresh: true,
      recovery: { store: memoryRecoveryStore(), maxCopies: 4, maxBytes: 1 << 20 },
      autosave: { mode: 'destination', delayMs: 60_000, schedule: timer.schedule },
    });
    let notes = 0;
    saves.subscribe(() => (notes += 1));
    src.emit();
    const release = dest.hold();
    const first = saves.save();
    await settle();
    src.emit();
    const waiting = saves.save();
    await settle();
    const handlesBefore = saves.work().openHandles;
    const cancels = timer.cancels;
    saves.close();
    const handlesClosed = saves.work().openHandles;
    release();
    const [r1, r2] = await Promise.all([first, waiting]);
    const sha = (b: Uint8Array | null) => (b ? createHash('sha256').update(b).digest('hex') : '');
    out['files.save-close.active'] = {
      first: r1.ok ? 'saved' : r1.code,
      waiting: r2.ok ? 'saved' : r2.code,
      handles: [handlesBefore, handlesClosed, saves.work().openHandles],
      retained: saves.work().retainedBytes,
      exact: sha(dest.bytes) === sha(plainBook(1)),
      live: src.live,
      cancels: timer.cancels - cancels,
      closed: saves.state().closed,
      autosave: saves.state().autosave,
      writes: dest.writes,
    };
    const n = notes;
    const c2 = timer.cancels;
    saves.close();
    const again = await saves.save();
    out['files.save-close.disposed'] = {
      notes: notes - n,
      cancels: timer.cancels - c2,
      code: again.ok ? 'saved' : again.code,
      writes: dest.writes,
      live: src.live,
    };
  }
  return out;
}
