// The pinned acceptance profile of the failure harness (server-workbook-calculation task 1.4).
// Source: design.md section 6, "Resource limits and failure containment", the profile table, and
// validation.md, "Checks to add before release" (cgroup values). ECMA-376 is silent on server
// resources: design section 1 makes them project decisions.
//
// The values are literals from the design text, not imports. A test compares them with the
// owning modules (isolation, admission, residency, transport), so a drift in either place fails.
// A live evidence file quotes `PROFILE_ID` and `profileSha256()`. Any other value is unpinned.
import { createHash } from 'node:crypto';

const KiB = 1024;
const MiB = 1024 * KiB;
const GiB = 1024 * MiB;

/** The fixed name of this profile. A new profile gets a new name. */
export const PROFILE_ID = 'server-limits/design-6/1';

export const LIMITS_PROFILE = Object.freeze({
  host: Object.freeze({
    envelopeMemoryBytes: 4 * GiB,
    envelopeCpuCores: 4,
    supervisorReserveBytes: GiB,
    maxWorkers: 2,
    spareBytes: GiB,
  }),
  worker: Object.freeze({
    cpuCores: 1,
    softMemoryBytes: 768 * MiB,
    hardMemoryBytes: GiB,
    swapBytes: 0,
  }),
  queue: Object.freeze({
    calculationGlobal: 32,
    calculationPerTenant: 4,
    pendingRunsPerWorkbook: 1,
    metadataBytes: 64 * KiB,
    editBatchesPerSession: 8,
    editBytesPerSession: 512 * KiB,
  }),
  transport: Object.freeze({
    pageBytes: 256 * KiB,
    sessionWindowPages: 4,
    inFlightBytes: 16 * MiB,
  }),
  storage: Object.freeze({
    activeBytes: GiB,
    idleBytes: 256 * MiB,
    saveSlotBytes: GiB,
    totalBytes: 4 * GiB,
  }),
  time: Object.freeze({
    jobCpuMicros: 30_000_000,
    jobElapsedMs: 60_000,
    queueExpiryMs: 10_000,
    cancelAckMs: 250,
  }),
  lifetime: Object.freeze({
    idleWorkerMs: 300_000,
    activeSessions: 2,
    idleSessions: 4,
  }),
  /**
   * The cgroup v2 files, read from outside the worker groups before work starts (validation.md,
   * "Checks to add before release"). The worker values come from the design table. The run parent
   * holds the host envelope (4 GiB, four cores). The work group holds the two workers (2 GiB, two
   * cores). The task counts of both are project values of the isolation owner.
   */
  cgroup: Object.freeze({
    worker: Object.freeze({
      memoryMax: '1073741824',
      swapMax: '0',
      cpuMax: '100000 100000',
      pidsMax: '64',
    }),
    work: Object.freeze({
      memoryMax: '2147483648',
      swapMax: '0',
      cpuMax: '200000 100000',
      pidsMax: '160',
    }),
    parent: Object.freeze({
      memoryMax: '4294967296',
      swapMax: '0',
      cpuMax: '400000 100000',
      pidsMax: '512',
    }),
  }),
  /** Acceptance targets from validation.md, "Size and failure matrix". */
  targets: Object.freeze({
    secondSessionEditMs: 1_000,
    supervisorCleanupDeltaBytes: 32 * MiB,
  }),
});

export type LimitsProfile = typeof LIMITS_PROFILE;

/** JSON with sorted keys, so the digest does not depend on property order. */
export function canonicalJson(value: unknown): string {
  if (value === null || typeof value !== 'object') return JSON.stringify(value);
  if (Array.isArray(value)) return `[${value.map(canonicalJson).join(',')}]`;
  const keys = Object.keys(value).sort();
  return `{${keys
    .map((k) => `${JSON.stringify(k)}:${canonicalJson((value as Record<string, unknown>)[k])}`)
    .join(',')}}`;
}

/** The SHA-256 of the canonical profile, in lowercase hex. */
export function profileSha256(profile: unknown = LIMITS_PROFILE): string {
  return createHash('sha256')
    .update(canonicalJson({ id: PROFILE_ID, profile }))
    .digest('hex');
}
