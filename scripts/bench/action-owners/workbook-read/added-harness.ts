// The identity of the probe harness of the families that the workbook read owner added for the
// edit facade (server task 2.3): `edit` and its fault controls. It works as `harness.ts` does, with
// the same bounded `harnessDigest`. It lives apart from `harness.ts`, so the harness files of the
// first families keep their bytes, and the input digests of their records stay the same.
//
// Each added family hashes the files that every first family hashes, then this module, then its
// own modules. A changed file of any of them changes the digest.
import { harnessDigest, ROOT } from '../supervisor/harness.ts';

const OWN = 'scripts/bench/action-owners/workbook-read';
const COMMON = [
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  'scripts/bench/action-owners/supervisor/observe.ts',
  'scripts/bench/action-owners/supervisor/harness.ts',
  `${OWN}/added-harness.ts`,
];

/** The harness files of each added family, as fixed repository paths. */
export const ADDED_HARNESS_FILES = Object.freeze({
  edit: [...COMMON, `${OWN}/edit-checks.ts`],
  'edit-faults': [...COMMON, `${OWN}/edit-faults.ts`, `${OWN}/edit-checks.ts`],
} as const);

export type AddedFamily = keyof typeof ADDED_HARNESS_FILES;

/** The identity of an added family at the time its module loads. */
export function loadedAddedIdentity(family: AddedFamily): {
  readonly family: AddedFamily;
  readonly digest: string;
} {
  return Object.freeze({ family, digest: harnessDigest(ADDED_HARNESS_FILES[family]) });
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

/** The added families whose loaded, before and after digests do not all agree. */
export function changedAddedFamilies(
  loaded: ReadonlyMap<AddedFamily, string>,
  before: ReadonlyMap<AddedFamily, string>,
  after: ReadonlyMap<AddedFamily, string>
): AddedFamily[] {
  return (Object.keys(ADDED_HARNESS_FILES) as AddedFamily[]).filter((family) => {
    const l = loaded.get(family);
    return l === undefined || l !== before.get(family) || l !== after.get(family);
  });
}
