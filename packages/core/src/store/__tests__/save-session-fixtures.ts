// Shared fixtures of the save session tests: a store source, a destination in memory with
// faults, a manual scheduler, and a session over a plain workbook.

import {
  WorkbookDocumentStore,
  createWorkbookSaveSession,
  memoryRecoveryStore,
  readXlsx,
  saveXlsx,
  type DestinationWrite,
  type RecoveryStore,
  type WorkbookDestination,
  type WorkbookSaveSource,
  type XlsxPackage,
} from '../index.ts';
import { plainWorkbook } from './file-variants.ts';

export function open(bytes: Uint8Array): XlsxPackage {
  const read = readXlsx(bytes);
  if (!read.ok) throw new Error(`does not read: ${read.error.reason}`);
  return read.pkg;
}

export interface SourceFlags {
  busy: boolean;
  requests: number;
  corrupt: boolean;
  readonly source: WorkbookSaveSource;
}

/** A source over a document store, with a busy flag and a count of byte requests. */
export function storeSource(store: WorkbookDocumentStore): SourceFlags {
  const s: SourceFlags = {
    busy: false,
    requests: 0,
    corrupt: false,
    source: {
      revision: () => store.revision,
      bytes: () => {
        s.requests += 1;
        const bytes: Uint8Array = s.corrupt ? new Uint8Array([1, 2, 3]) : saveXlsx(store.package);
        return { bytes, revision: store.revision };
      },
      busy: () => s.busy,
      subscribe: (listener: () => void) => store.subscribe(() => listener()),
    },
  };
  return s;
}

export interface MemoryDestination {
  bytes: Uint8Array | null;
  writes: number;
  fail: false | 'failed' | 'conflict' | 'throw';
  hold: boolean;
  release: () => void;
  external(bytes: Uint8Array): void;
  /**
   * The behavior of the destination. A test replaces a hook to inject a fault: the session takes
   * the functions of `destination` when it starts, and these call the hooks of the moment.
   */
  hooks: WorkbookDestination;
  readonly destination: WorkbookDestination;
}

/** A destination in memory, with a version for each write, an external writer, and faults. */
export function memoryDestination(initial: Uint8Array | null): MemoryDestination {
  let version = initial ? 1 : 0;
  const d: MemoryDestination = {
    bytes: initial,
    writes: 0,
    fail: false,
    /** Holds each write until `release()` when set. */
    hold: false,
    release: () => {},
    external(bytes: Uint8Array) {
      d.bytes = bytes;
      version += 1;
    },
    destination: {
      version: () => d.hooks.version(),
      write: (bytes, expected) => d.hooks.write(bytes, expected),
    },
    hooks: {
      version: async () => (d.bytes ? `v${version}` : null),
      write: async (bytes: Uint8Array, expected: string | null): Promise<DestinationWrite> => {
        if (d.hold) await new Promise<void>((resolve) => (d.release = resolve));
        if (d.fail === 'throw') throw new Error('network down');
        if (d.fail) return { ok: false, reason: d.fail, detail: 'test fault' };
        if ((d.bytes ? `v${version}` : null) !== expected) return { ok: false, reason: 'conflict' };
        d.writes += 1;
        d.bytes = bytes.slice();
        version += 1;
        return { ok: true, version: `v${version}` };
      },
    },
  };
  return d;
}

export const setB1 = (store: WorkbookDocumentStore, value: number) =>
  store.transact([
    { op: 'setCellValue', sheet: 'Input', ref: 'B1', value: { type: 'number', value } },
  ]);

/** A manual scheduler: `tick()` runs the pending task. */
export function manualSchedule() {
  const m = {
    pending: null as null | (() => void),
    armed: 0,
    schedule: (run: () => void) => {
      m.armed += 1;
      m.pending = run;
      return () => {
        if (m.pending === run) m.pending = null;
      };
    },
    tick() {
      const run = m.pending;
      m.pending = null;
      run?.();
    },
  };
  return m;
}

export const settle = () => new Promise((r) => setTimeout(r, 0));

export function setup(options: { recovery?: boolean; maxCopies?: number; maxBytes?: number } = {}) {
  const original = plainWorkbook();
  const store = new WorkbookDocumentStore(open(original));
  const src = storeSource(store);
  const dest = memoryDestination(original);
  const recovery = memoryRecoveryStore();
  const session = createWorkbookSaveSession({
    id: 'tab-1',
    source: src.source,
    destination: dest.destination,
    version: 'v1',
    ...(options.recovery
      ? {
          recovery: {
            store: recovery,
            maxCopies: options.maxCopies ?? 3,
            maxBytes: options.maxBytes ?? 10_000_000,
          },
        }
      : {}),
  });
  return { original, store, src, dest, recovery, session };
}

/** Read the test's current record for an id returned by the save session. */
export async function savedRecoveryBytes(store: RecoveryStore, id: string) {
  const copy = (await store.list()).find((c) => c.id === id);
  if (!copy) throw new Error('test copy missing');
  return store.get(copy);
}
