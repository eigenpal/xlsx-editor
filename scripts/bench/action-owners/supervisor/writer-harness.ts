// The identity of the probe harness of the families that the supervisor owner added for the writer
// (server task 2.3): `writer` and its fault controls. It works as `added-harness.ts` does, with the
// same bounded `harnessDigest`. It lives apart from `harness.ts` and `added-harness.ts`, so the
// harness files of the earlier families keep their bytes, and the input digests of their records
// stay the same.
//
// Each writer family hashes the files that every earlier family hashes, then this module and
// `writer-subjects.ts`, then its own modules. A changed file of any of them changes the digest.
import { harnessDigest, ROOT } from './harness.ts';

const OWN = 'scripts/bench/action-owners/supervisor';

/** The files of every earlier family, then the writer modules that every writer family uses. */
const COMMON = [
  `${OWN}/observe.ts`,
  `${OWN}/subjects.ts`,
  `${OWN}/harness.ts`,
  `${OWN}/added-subjects.ts`,
  `${OWN}/added-harness.ts`,
  `${OWN}/writer-subjects.ts`,
  `${OWN}/writer-harness.ts`,
];

/** The harness files of each writer family, as fixed repository paths. */
export const WRITER_HARNESS_FILES = Object.freeze({
  writer: [...COMMON, `${OWN}/prepare-checks.ts`],
  'writer-faults': [...COMMON, `${OWN}/writer-faults.ts`, `${OWN}/prepare-checks.ts`],
} as const);

export type WriterFamily = keyof typeof WRITER_HARNESS_FILES;

/** The identity of a writer family at the time its module loads. */
export function loadedWriterIdentity(family: WriterFamily): {
  readonly family: WriterFamily;
  readonly digest: string;
} {
  return Object.freeze({ family, digest: harnessDigest(WRITER_HARNESS_FILES[family]) });
}

/** Reads every writer family's digest now. A family that cannot be read is absent. */
export function currentWriterDigests(root = ROOT): Map<WriterFamily, string> {
  const out = new Map<WriterFamily, string>();
  for (const family of Object.keys(WRITER_HARNESS_FILES) as WriterFamily[]) {
    try {
      out.set(family, harnessDigest(WRITER_HARNESS_FILES[family], root));
    } catch {
      // Absent: `changedWriterFamilies` reports it.
    }
  }
  return out;
}

/** The writer families whose loaded, before and after digests do not all agree. */
export function changedWriterFamilies(
  loaded: ReadonlyMap<WriterFamily, string>,
  before: ReadonlyMap<WriterFamily, string>,
  after: ReadonlyMap<WriterFamily, string>
): WriterFamily[] {
  return (Object.keys(WRITER_HARNESS_FILES) as WriterFamily[]).filter((family) => {
    const l = loaded.get(family);
    return l === undefined || l !== before.get(family) || l !== after.get(family);
  });
}
