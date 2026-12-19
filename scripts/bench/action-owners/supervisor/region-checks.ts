// Executed checks of `FileRegionStore.dispose` (server-workbook-calculation task 1.3, design
// section 6, "Storage"). Each check creates the real store over one 16 KiB file in a new private
// temporary folder, with the region layout of the tiny residency profile below, and removes the
// folder at the end. The outcome holds fixed tokens only, never the path.
import { lstat, mkdtemp, readdir, rm, unlink } from 'node:fs/promises';
import { tmpdir } from 'node:os';
import { join } from 'node:path';
import {
  resolveResidencyProfile,
  type ResidencyProfile,
} from '../../../../packages/server/src/residency/limits.ts';
import {
  FileRegionStore,
  layoutFor,
} from '../../../../packages/server/src/residency/region-store.ts';
import { code, runCase, syntheticBytes, type Observation } from './observe.ts';
import { STORE_DISPOSE } from './subjects.ts';
import { loadedIdentity } from './harness.ts';

/** The harness identity of this family, taken when the module loads: the code that runs. */
export const REGION_IDENTITY = loadedIdentity('region');

/** The tiny residency profile: a 16 KiB store with a 4 KiB save slot. */
export const TINY_RESIDENCY = Object.freeze({
  activeStorageBytes: 4096,
  idleStorageBytes: 1024,
  saveSlotBytes: 4096,
  totalStorageBytes: 16384,
  ioChunkBytes: 256,
  idleWorkerTimeoutMs: 60_000,
  idleRetentionMs: 120_000,
});

export function tinyProfile(): ResidencyProfile {
  const r = resolveResidencyProfile(TINY_RESIDENCY);
  if (!r.ok) throw new Error('profile');
  return r.profile;
}

const PAYLOAD = syntheticBytes(16, 5);
const REGION = 1;
const OFFSET = 8;

/** The store members that a check calls. A fault control substitutes a double. */
export type StoreUnderTest = Pick<FileRegionStore, 'write' | 'read' | 'sync' | 'check' | 'dispose'>;
export type StoreFactory = (path: string) => Promise<StoreUnderTest>;

export const realStore: StoreFactory = (path) => {
  const profile = tinyProfile();
  return FileRegionStore.create(path, layoutFor(profile), profile.ioChunkBytes);
};

async function present(path: string): Promise<boolean> {
  try {
    await lstat(path);
    return true;
  } catch {
    return false;
  }
}

async function outcomeOf(run: () => Promise<unknown>): Promise<string> {
  try {
    await run();
    return 'ok';
  } catch (error) {
    return error instanceof Error && error.message === 'store closed' ? 'closed' : 'rejected';
  }
}

async function inFolder<T>(run: (dir: string, path: string) => Promise<T>): Promise<T> {
  const dir = await mkdtemp(join(tmpdir(), 'xlsx-region-check-'));
  try {
    return await run(dir, join(dir, 'regions.bin'));
  } finally {
    await rm(dir, { recursive: true, force: true });
  }
}

/** Write and read back, keep the layout, dispose, then use the store. */
export function disposeActive(make: StoreFactory = realStore) {
  return inFolder(async (_dir, path) => {
    const store = await make(path);
    await store.write(REGION, OFFSET, PAYLOAD);
    const back = new Uint8Array(PAYLOAD.length);
    await store.read(REGION, OFFSET, back);
    await store.sync();
    const kept = await store.check();
    await store.dispose();
    return code([
      ['trip', back.every((b, i) => b === PAYLOAD[i]) ? 'equal' : 'differs'],
      ['layout', kept.sizeUnchanged && kept.allocationUnchanged ? 'kept' : 'changed'],
      ['file', (await present(path)) ? 'retained' : 'removed'],
      ['write', await outcomeOf(() => store.write(REGION, OFFSET, PAYLOAD))],
      ['read', await outcomeOf(() => store.read(REGION, OFFSET, back))],
    ]);
  });
}

/** The file is gone before dispose: dispose refuses once, then stays closed. */
export function disposeUnlinked(make: StoreFactory = realStore) {
  return inFolder(async (_dir, path) => {
    const store = await make(path);
    await unlink(path);
    const first = await outcomeOf(() => store.dispose());
    const again = await outcomeOf(() => store.dispose());
    return code([
      ['dispose', first],
      ['again', again],
      ['file', (await present(path)) ? 'present' : 'absent'],
      ['sync', await outcomeOf(() => store.sync())],
    ]);
  });
}

/** A second dispose: no error, no file, no entry in the folder. */
export function disposeAgain(make: StoreFactory = realStore) {
  return inFolder(async (dir, path) => {
    const store = await make(path);
    await store.dispose();
    const again = await outcomeOf(() => store.dispose());
    return code([
      ['again', again],
      ['file', (await present(path)) ? 'present' : 'absent'],
      ['dir', (await readdir(dir)).length],
      ['sync', await outcomeOf(() => store.sync())],
    ]);
  });
}

interface RegionCase {
  readonly check: string;
  readonly state: Observation['state'];
  readonly role: Observation['role'];
  readonly expected: string;
  readonly body: (make: StoreFactory) => Promise<string>;
}

const DISPOSE = 'supervisor.region-store.dispose';

export const REGION_CASES: readonly RegionCase[] = [
  {
    check: `${DISPOSE}.active.after-io`,
    state: 'active',
    role: 'positive',
    expected: 'trip-equal.layout-kept.file-removed.write-closed.read-closed',
    body: disposeActive,
  },
  {
    check: `${DISPOSE}.active.file-gone`,
    state: 'active',
    role: 'control',
    expected: 'dispose-rejected.again-ok.file-absent.sync-closed',
    body: disposeUnlinked,
  },
  {
    check: `${DISPOSE}.disposed.again`,
    state: 'disposed',
    role: 'positive',
    expected: 'again-ok.file-absent.dir-0.sync-closed',
    body: disposeAgain,
  },
];

export async function regionChecks(
  make: StoreFactory = realStore,
  cases: readonly RegionCase[] = REGION_CASES
): Promise<Observation[]> {
  const out: Observation[] = [];
  for (const k of cases) {
    out.push(
      await runCase({
        id: STORE_DISPOSE,
        check: k.check,
        adapter: 'core',
        state: k.state,
        role: k.role,
        input: {
          harness: 'region-file',
          source: REGION_IDENTITY.digest,
          profile: TINY_RESIDENCY,
          region: REGION,
          offset: OFFSET,
          payload: PAYLOAD,
          check: k.check,
        },
        expected: k.expected,
        run: () => k.body(make),
      })
    );
  }
  return out;
}
