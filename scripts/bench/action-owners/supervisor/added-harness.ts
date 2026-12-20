// The identity of the probe harness of the families that the supervisor owner added after its
// first ones: `upload`, `command` and their fault controls. It works as `harness.ts` does, with the
// same bounded `harnessDigest`. It lives apart from `harness.ts`, so the harness files of the
// first families keep their bytes, and the input digests of their records stay the same.
//
// Each added family hashes the files that every first family hashes (the observation helpers,
// `subjects.ts` and `harness.ts`), then this module and `added-subjects.ts`, then its own module and
// the modules and test hosts that it loads. A changed file of any of them changes the digest.
import { harnessDigest, ROOT } from './harness.ts';

const OWN = 'scripts/bench/action-owners/supervisor';

/** The files of every first family, then the added modules that every added family uses. */
const COMMON = [
  `${OWN}/observe.ts`,
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  `${OWN}/added-subjects.ts`,
  `${OWN}/added-harness.ts`,
];

/** The harness files of each added family, as fixed repository paths. */
export const ADDED_HARNESS_FILES = Object.freeze({
  upload: [...COMMON, `${OWN}/upload-checks.ts`],
  command: [
    ...COMMON,
    `${OWN}/command-checks.ts`,
    // The in-process fake executor of the supervisor tests: the host of every command.
    'packages/server/src/supervisor/__tests__/fakes.ts',
  ],
  'added-faults': [
    ...COMMON,
    `${OWN}/added-faults.ts`,
    `${OWN}/upload-checks.ts`,
    `${OWN}/command-checks.ts`,
  ],
} as const);

export type AddedFamily = keyof typeof ADDED_HARNESS_FILES;

/** The identity of an added family at the time its module loads. */
export function loadedAddedIdentity(family: AddedFamily): {
  readonly family: AddedFamily;
  readonly digest: string;
} {
  return Object.freeze({ family, digest: harnessDigest(ADDED_HARNESS_FILES[family]) });
}

/** The added families whose loaded, before and after digests do not all agree. */
export function changedAddedFamilies(
  loaded: ReadonlyMap<AddedFamily, string>,
  before: ReadonlyMap<AddedFamily, string>,
  after: ReadonlyMap<AddedFamily, string>
): AddedFamily[] {
  const out: AddedFamily[] = [];
  for (const family of Object.keys(ADDED_HARNESS_FILES) as AddedFamily[]) {
    const l = loaded.get(family);
    if (l === undefined || l !== before.get(family) || l !== after.get(family)) out.push(family);
  }
  return out;
}

/** Reads every added family's digest now. A family that cannot be read is absent. */
export function currentAddedDigests(root = ROOT): Map<AddedFamily, string> {
  const out = new Map<AddedFamily, string>();
  for (const family of Object.keys(ADDED_HARNESS_FILES) as AddedFamily[]) {
    try {
      out.set(family, harnessDigest(ADDED_HARNESS_FILES[family], root));
    } catch {
      // Absent: `changedAddedFamilies` reports it.
    }
  }
  return out;
}
