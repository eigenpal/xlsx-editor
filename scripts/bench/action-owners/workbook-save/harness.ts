// The identity of the probe harness of the workbook save owner. A check's settings live in its
// source and in the test hosts that it loads, so every input digest covers the bytes of the
// harness files of its family, from a fixed list of repository paths. A changed setting or
// scenario changes the digest, and a record cannot pass as the old input.
//
// Each family module takes its identity when it loads: the code that runs. `runChecks` reads the
// same files again before and after the run; the three digests must agree. Reads are bounded by
// the supervisor owner's `harnessDigest`: known paths, regular files, inside the repository.
import { harnessDigest, ROOT } from '../supervisor/harness.ts';

const OWN = 'scripts/bench/action-owners/workbook-save';
const COMMON = [
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  'scripts/fixtures/builder.ts',
];
/** The result ledger test host of the server: a real writer, a ledger and supplied results. */
const LEDGER_HOST = ['packages/server/src/workbook-results/__tests__/results-fixtures.ts'];

/** The writer host of the supervisor tests: the real supervisor over the fake executor. */
const WRITER_HOST = [
  'packages/server/src/supervisor/__tests__/writer-host.ts',
  'packages/server/src/supervisor/__tests__/fakes.ts',
];
/** The host authority of the authority tests. */
const AUTHORITY_HOST = ['packages/server/src/authority/__tests__/support.ts'];

/** The harness files of each family, as fixed repository paths. */
export const HARNESS_FILES = Object.freeze({
  write: [...COMMON, `${OWN}/write-checks.ts`],
  save: [...COMMON, `${OWN}/save-checks.ts`, ...LEDGER_HOST],
  ledger: [...COMMON, `${OWN}/ledger-checks.ts`, ...LEDGER_HOST],
  coordinator: [...COMMON, `${OWN}/coordinator-checks.ts`, ...WRITER_HOST],
  facade: [...COMMON, `${OWN}/facade-checks.ts`, ...WRITER_HOST, ...AUTHORITY_HOST],
  retry: [
    ...COMMON,
    `${OWN}/retry-checks.ts`,
    `${OWN}/save-checks.ts`,
    `${OWN}/write-checks.ts`,
    ...LEDGER_HOST,
  ],
  faults: [
    ...COMMON,
    `${OWN}/faults.ts`,
    `${OWN}/write-checks.ts`,
    `${OWN}/save-checks.ts`,
    `${OWN}/ledger-checks.ts`,
    `${OWN}/retry-checks.ts`,
    `${OWN}/coordinator-checks.ts`,
    `${OWN}/facade-checks.ts`,
    ...LEDGER_HOST,
    ...WRITER_HOST,
    ...AUTHORITY_HOST,
  ],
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
