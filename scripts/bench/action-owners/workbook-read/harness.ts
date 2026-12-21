// The identity of the probe harness of the workbook read owner. A check's settings live in its
// source and in its fixtures: limits, queries, cases, the committed generated workbooks and the
// catalog that states their contents. So every input digest covers the bytes of the harness
// files of its family, from a fixed list of repository paths. A changed setting, scenario or
// fixture changes the digest, and a record cannot pass as the old input.
//
// Each family module takes its identity when it loads: the code that runs. `runChecks` reads the
// same files again before and after the run; the three digests must agree. Reads are bounded by
// the supervisor owner's `harnessDigest`: known paths, regular files, inside the repository.
import { harnessDigest } from '../supervisor/harness.ts';

const OWN = 'scripts/bench/action-owners/workbook-read';
const COMMON = [
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
];

/** The harness files of each family, as fixed repository paths. */
export const HARNESS_FILES = Object.freeze({
  read: [
    ...COMMON,
    `${OWN}/read-checks.ts`,
    `${OWN}/read-session.ts`,
    `${OWN}/facade-checks.ts`,
    `${OWN}/owner-checks.ts`,
    // The independent route of the expected open counts.
    `${OWN}/package-route.ts`,
    // The supervisor owner's in-process fake executor: the host of every view.
    'packages/server/src/supervisor/__tests__/fakes.ts',
    'fixtures/items/items-manual.xlsx',
  ],
  source: [
    ...COMMON,
    `${OWN}/source-checks.ts`,
    `${OWN}/package-route.ts`,
    'fixtures/items/items-manual.xlsx',
    'fixtures/pivot/pivot-shared-cache.xlsx',
    // The catalogs that state the fixture contents: the independent expected values.
    'scripts/fixtures/items-catalog.ts',
    'scripts/fixtures/pivot-report-cases.ts',
    'scripts/fixtures/builder.ts',
  ],
  upload: [...COMMON, `${OWN}/upload-checks.ts`],
  faults: [...COMMON, `${OWN}/faults.ts`],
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
export function currentDigests(): Map<Family, string> {
  const out = new Map<Family, string>();
  for (const family of Object.keys(HARNESS_FILES) as Family[]) {
    try {
      out.set(family, harnessDigest(HARNESS_FILES[family]));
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
