// The identity of the probe harness. A check's settings live in its source: ordinals, revisions,
// synthetic bytes, handlers, wait limits and limits objects. So every input digest covers the
// bytes of the harness files of its family, from a fixed list of repository paths. A changed
// setting or scenario then changes the digest, and the record cannot pass as the old input.
//
// Each family module computes its identity when it loads (`loadedIdentity`), which is the code
// that runs. `runChecks` reads the same files again before and after the run; the three digests
// must agree, or the run gives no records. Reads are bounded: known paths only, regular files
// only, inside the repository, at most 512 KiB each.
import { createHash } from 'node:crypto';
import { lstatSync, readFileSync, realpathSync } from 'node:fs';
import { join, resolve, sep } from 'node:path';

export const ROOT = resolve(import.meta.dir, '../../../..');
const MAX_FILE_BYTES = 512 * 1024;
const OWN = 'scripts/bench/action-owners/supervisor';
const ISOLATION_TESTS = 'packages/server/src/isolation/__tests__';

/** Files that every family uses: the observation helpers and the fixed subjects. */
const COMMON = [`${OWN}/observe.ts`, `${OWN}/subjects.ts`, `${OWN}/harness.ts`];

/**
 * The harness files of each family, as fixed repository paths. A family lists its own module, the
 * modules whose settings it imports, and the isolation owner's test host when it uses it.
 */
export const HARNESS_FILES = Object.freeze({
  capsule: [...COMMON, `${OWN}/capsule-checks.ts`],
  gate: [...COMMON, `${OWN}/gate-checks.ts`],
  region: [...COMMON, `${OWN}/region-checks.ts`],
  supervisor: [
    ...COMMON,
    `${OWN}/supervisor-checks.ts`,
    `${OWN}/region-checks.ts`,
    `${ISOLATION_TESTS}/fake-host.ts`,
    // The test host imports it as its default payload, so it is part of the loaded host.
    'packages/server/src/isolation/test-payload.ts',
  ],
  link: [
    ...COMMON,
    `${OWN}/worker-link-checks.ts`,
    `${OWN}/capsule-checks.ts`,
    `${OWN}/region-checks.ts`,
  ],
  faults: [...COMMON, `${OWN}/faults.ts`],
} as const);

export type Family = keyof typeof HARNESS_FILES;

/** SHA-256 over each path and its bytes, in the given order. Throws for an unsafe or large file. */
export function harnessDigest(paths: readonly string[], root = ROOT): string {
  const realRoot = realpathSync(root);
  const hash = createHash('sha256');
  for (const path of paths) {
    const full = join(root, path);
    const st = lstatSync(full);
    if (!st.isFile() || st.size > MAX_FILE_BYTES) throw new Error('harness file refused');
    if (!realpathSync(full).startsWith(realRoot + sep))
      throw new Error('harness file outside root');
    hash.update(path).update('\0').update(readFileSync(full)).update('\0');
  }
  return hash.digest('hex');
}

/** The identity of a family at the time its module loads. */
export function loadedIdentity(family: Family): {
  readonly family: Family;
  readonly digest: string;
} {
  return Object.freeze({ family, digest: harnessDigest(HARNESS_FILES[family]) });
}

/** The families whose loaded, before and after digests do not all agree. */
export function changedFamilies(
  loaded: ReadonlyMap<Family, string>,
  before: ReadonlyMap<Family, string>,
  after: ReadonlyMap<Family, string>
): Family[] {
  const out: Family[] = [];
  for (const family of Object.keys(HARNESS_FILES) as Family[]) {
    const l = loaded.get(family);
    if (l === undefined || l !== before.get(family) || l !== after.get(family)) out.push(family);
  }
  return out;
}

/** Reads every family's digest now. A family that cannot be read is absent. */
export function currentDigests(root = ROOT): Map<Family, string> {
  const out = new Map<Family, string>();
  for (const family of Object.keys(HARNESS_FILES) as Family[]) {
    try {
      out.set(family, harnessDigest(HARNESS_FILES[family], root));
    } catch {
      // Absent: `changedFamilies` reports it.
    }
  }
  return out;
}
