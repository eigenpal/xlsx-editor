// The pinned profile of the workbook open and read study (server-workbook-calculation task 2.2;
// design section 6, "Resource limits and failure containment", for the worker group). ECMA-376 is
// silent on server resources: the design makes them project decisions.
//
// The values are literals. A test compares the worker values with `DESIGN_PROFILE` and the kind
// entry of `scripts/server-isolation/study-envelope.ts`, so a drift in either place fails. The
// evidence quotes `PROFILE_ID` and `profileSha256()`; the launcher refuses any other pin.
import { createHash } from 'node:crypto';
import { canonicalJson } from '../server-limits/profile';

const KiB = 1024;
const MiB = 1024 * KiB;

export const PROFILE_ID = 'server-calculation/open-read/1';

export const WORKBOOK_PROFILE = Object.freeze({
  /**
   * Trusted lower supervisor limits: a small store, since the inputs are small synthetic
   * workbooks. The store file preallocates the whole layout. The transport limits stay those of
   * the capsule (`createProductionSupervisor` refuses any).
   */
  supervisor: Object.freeze({
    residency: Object.freeze({
      activeStorageBytes: MiB,
      idleStorageBytes: 256 * KiB,
      saveSlotBytes: MiB,
      totalStorageBytes: 4 * MiB,
      ioChunkBytes: 64 * KiB,
    }),
    supervisor: Object.freeze({
      residentReserveBytes: 16 * MiB,
      computeBytes: 8 * MiB,
      maintenanceElapsedMs: 20_000,
      maintenanceCpuMicros: 10_000_000,
    }),
  }),
  /** The design worker group, read from outside while a worker lives. No lowering. */
  worker: Object.freeze({
    memoryMaxBytes: 1024 * MiB,
    swapMaxBytes: 0,
    cpuQuotaMicros: 100_000,
    cpuPeriodMicros: 100_000,
    pidsMax: 64,
  }),
  /** The deadline of one case: launch, load, reads and close of small inputs. */
  caseDeadlineMs: 120_000,
  /** The most outside readings of one case. */
  maxSamples: 32,
  /** The most supervisor or residency events that one case keeps. */
  maxEvents: 4096,
});

export type WorkbookProfile = typeof WORKBOOK_PROFILE;

/** The SHA-256 of the canonical profile, in lowercase hex. */
export function profileSha256(profile: unknown = WORKBOOK_PROFILE): string {
  return createHash('sha256')
    .update(canonicalJson({ id: PROFILE_ID, profile }))
    .digest('hex');
}
