// The identity of the probe harness of the workbook write owner. A check's settings live in its
// source and in the test hosts that it loads, so every input digest covers the bytes of the
// harness files of its family, from a fixed list of repository paths. A changed setting or
// scenario changes the digest, and a record cannot pass as the old input.
//
// Each family module takes its identity when it loads: the code that runs. `runChecks` reads the
// same files again before and after the run; the three digests must agree. Reads are bounded by
// the supervisor owner's `harnessDigest`: known paths, regular files, inside the repository.
import { harnessDigest, ROOT } from '../supervisor/harness.ts';

const OWN = 'scripts/bench/action-owners/workbook-write';
const COMMON = [
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
];
/** The in-process supervisor side of the writer handlers, and what it loads. */
const WRITER_HOST = [
  'packages/server/src/workbook-writer/__tests__/harness.ts',
  'packages/server/src/journal/__tests__/doubles.ts',
  'scripts/fixtures/builder.ts',
];

/** The harness files of each family, as fixed repository paths. */
export const HARNESS_FILES = Object.freeze({
  window: [...COMMON, `${OWN}/window-checks.ts`],
  writer: [...COMMON, `${OWN}/writer-checks.ts`, ...WRITER_HOST],
  faults: [...COMMON, `${OWN}/faults.ts`, `${OWN}/window-checks.ts`, `${OWN}/writer-checks.ts`],
} as const);

export type Family = keyof typeof HARNESS_FILES;

/** The identity of a family at the time its module loads. */
export function loadedIdentity(family: Family): {
  readonly family: Family;
  readonly digest: string;
} {
  return Object.freeze({ family, digest: harnessDigest(HARNESS_FILES[family]) });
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

/** The families whose loaded, before and after digests do not all agree. */
export function changedFamilies(
  loaded: ReadonlyMap<Family, string>,
  before: ReadonlyMap<Family, string>,
  after: ReadonlyMap<Family, string>
): Family[] {
  return (Object.keys(HARNESS_FILES) as Family[]).filter((family) => {
    const l = loaded.get(family);
    return l === undefined || l !== before.get(family) || l !== after.get(family);
  });
}
