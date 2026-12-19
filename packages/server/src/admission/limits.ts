/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Admission limits (server-workbook-calculation design section 6, "Resource limits and failure
 * containment"). ECMA-376 is silent on scheduling, transport and budgets. Design section 1 marks
 * them as project decisions, so each value here cites the design profile or is a named proposal.
 *
 * All values are proposed and unmeasured. Units: bytes, CPU microseconds, monotonic milliseconds.
 * Only trusted configuration can lower a value. Nothing can raise a value above this profile, and
 * no workbook setting or request can change one.
 */

const KIB = 1024;
const MIB = 1024 * KIB;

export interface AdmissionLimits {
  /** Calculation requests, queued and running, across the service. Design: 32. */
  readonly calculationGlobal: number;
  /** Calculation requests, queued and running, for one tenant. Design: four. */
  readonly calculationPerTenant: number;
  /** Request metadata, checked before any body read. Design: 64 KiB. */
  readonly metadataBytes: number;
  /** Edit batches, queued and running, for one session. Design: eight. */
  readonly editBatchesPerSession: number;
  /** Edit body bytes, queued and running, for one session. Design: 512 KiB. */
  readonly editBytesPerSession: number;
  /** Intake pauses at this batch count, before the hard limit. Proposal: six of eight. */
  readonly editPauseBatches: number;
  /** Intake pauses at this byte count, before the hard limit. Proposal: 384 KiB of 512 KiB. */
  readonly editPauseBytes: number;
  /** Sessions with queued or running work. Design: two active and four idle sessions. */
  readonly sessionLanes: number;
  /** Resident workers. Design: at most two. */
  readonly workers: number;
  /** A worker refuses new work at this estimated or sampled usage. Design: 768 MiB. */
  readonly workerSoftMemoryBytes: number;
  /** The hard process-group limit that isolation must prove. Design: 1 GiB. */
  readonly workerHardMemoryBytes: number;
  /** Fixed headroom over the estimates of one worker. Design "Memory accounting": 32 MiB. */
  readonly calibrationReserveBytes: number;
  /** Worker memory that only edits can use. Proposal: 16 MiB, for small edits. */
  readonly editReserveBytes: number;
  /** A worker memory sample older than this is stale for untrusted work. Proposal: 5 s. */
  readonly memorySampleMaxAgeMs: number;
  /** Pinned result layers for one worker, including readers and pending publication. Design: 2. */
  readonly pinsPerWorker: number;
  /** Pin holds on one worker, across its layers. Proposal: eight. */
  readonly pinHoldsPerWorker: number;
  /** Sessions with a resident reservation on one worker. Proposal: two, for a transfer. */
  readonly residentSessionsPerWorker: number;
  /** CPU for one job across all its attempts. Design: 30 CPU seconds. */
  readonly jobCpuMicros: number;
  /** Elapsed time for one job across all its attempts. Design: 60 seconds. */
  readonly jobElapsedMs: number;
  /** A queued request expires after this wait. Design: 10 seconds. */
  readonly queueExpiryMs: number;
  /** Terminate a worker that does not acknowledge a cancellation in this time. Design: 250 ms. */
  readonly cancelAckMs: number;
  /** Attempts for one job, the first included. Proposal: three. */
  readonly attemptsPerJob: number;
  /** Failures at one input revision before quarantine. Proposal: two. */
  readonly quarantineFailures: number;
  /**
   * Requests that one coalesced calculation serves, each with its identity. Every request counts
   * toward the calculation limits, so this cannot exceed the tenant limit. Proposal: four.
   */
  readonly contributorsPerJob: number;
  /**
   * Workbooks with a ledger of budgets, failures and request identities. A ledger with a charged
   * input is never dropped, so a full table refuses a new workbook. Proposal: 32.
   */
  readonly workbookLedgers: number;
  /** Workbook ledgers for one tenant, so one tenant cannot fill the table. Proposal: eight. */
  readonly ledgersPerTenant: number;
  /** Ended job effects that wait for the next `dispatch` or `tick`. Proposal: 32. */
  readonly pendingEffects: number;
  /**
   * An idle ledger without charges, but with request identities, is kept at least this long. It
   * can only grow. Proposal: 10 minutes.
   */
  readonly ledgerRetentionMs: number;
  /** Input revisions with a budget and failure entry in one workbook ledger. Proposal: 64. */
  readonly inputEntries: number;
  /** Session generations remembered for one workbook. Proposal: two. */
  readonly sessionsPerWorkbook: number;
  /** Request identities remembered for one session. Proposal: 256. */
  readonly requestLinks: number;
  /** Retry tokens for one tenant. Proposal: burst of four, one token each second. */
  readonly retryBurst: number;
  readonly retryRefillMs: number;
  /** Progress updates forwarded for one session. Proposal: burst of four, one each 250 ms. */
  readonly progressBurst: number;
  readonly progressRefillMs: number;
  /** Highest tenant scheduling weight that trusted configuration can give. Proposal: eight. */
  readonly tenantWeightMax: number;
  /** Ended job records kept for diagnostics, without identifiers. Proposal: 256. */
  readonly records: number;
}

/** The initial acceptance profile of design section 6. */
export const ADMISSION_PROFILE: AdmissionLimits = Object.freeze({
  calculationGlobal: 32,
  calculationPerTenant: 4,
  metadataBytes: 64 * KIB,
  editBatchesPerSession: 8,
  editBytesPerSession: 512 * KIB,
  editPauseBatches: 6,
  editPauseBytes: 384 * KIB,
  sessionLanes: 6,
  workers: 2,
  workerSoftMemoryBytes: 768 * MIB,
  workerHardMemoryBytes: 1024 * MIB,
  calibrationReserveBytes: 32 * MIB,
  editReserveBytes: 16 * MIB,
  memorySampleMaxAgeMs: 5_000,
  pinsPerWorker: 2,
  pinHoldsPerWorker: 8,
  residentSessionsPerWorker: 2,
  jobCpuMicros: 30_000_000,
  jobElapsedMs: 60_000,
  queueExpiryMs: 10_000,
  cancelAckMs: 250,
  attemptsPerJob: 3,
  quarantineFailures: 2,
  contributorsPerJob: 4,
  workbookLedgers: 32,
  ledgersPerTenant: 8,
  pendingEffects: 32,
  ledgerRetentionMs: 600_000,
  inputEntries: 64,
  sessionsPerWorkbook: 2,
  requestLinks: 256,
  retryBurst: 4,
  retryRefillMs: 1_000,
  progressBurst: 4,
  progressRefillMs: 250,
  tenantWeightMax: 8,
  records: 256,
});

/**
 * Values where a larger number is stricter, so they can only rise: a refill interval (a longer
 * interval is a lower rate), the ledger retention (a longer retention forgets later) and the
 * memory reserves (a larger reserve admits less work).
 */
const RISE_ONLY: ReadonlySet<keyof AdmissionLimits> = new Set<keyof AdmissionLimits>([
  'retryRefillMs',
  'progressRefillMs',
  'ledgerRetentionMs',
  'calibrationReserveBytes',
  'editReserveBytes',
]);

export type LimitsRefusal =
  | { readonly ok: false; readonly reason: 'unknown-limit'; readonly limit: string }
  | { readonly ok: false; readonly reason: 'not-positive-integer'; readonly limit: string }
  | { readonly ok: false; readonly reason: 'looser-than-profile'; readonly limit: string }
  | { readonly ok: false; readonly reason: 'inconsistent'; readonly limit: string };

export type LimitsResult = { readonly ok: true; readonly limits: AdmissionLimits } | LimitsRefusal;

/**
 * Applies trusted lower limits to the profile. A value above the profile, an unknown key or a value
 * that is not a positive safe integer is refused. The function never clamps silently.
 */
export function resolveAdmissionLimits(
  lower: Readonly<Partial<Record<keyof AdmissionLimits, number>>> = {}
): LimitsResult {
  const profile = ADMISSION_PROFILE;
  const out: Record<string, number> = Object.create(null);
  for (const key of Object.keys(profile) as (keyof AdmissionLimits)[]) out[key] = profile[key];
  for (const key of Object.keys(lower)) {
    if (!Object.hasOwn(profile, key)) return { ok: false, reason: 'unknown-limit', limit: key };
    const name = key as keyof AdmissionLimits;
    const value = lower[name];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value <= 0) {
      return { ok: false, reason: 'not-positive-integer', limit: key };
    }
    const tighter = RISE_ONLY.has(name) ? value >= profile[name] : value <= profile[name];
    if (!tighter) return { ok: false, reason: 'looser-than-profile', limit: key };
    out[key] = value;
  }
  const limits = out as unknown as AdmissionLimits;
  const inconsistent = firstInconsistency(limits);
  if (inconsistent !== undefined) return { ok: false, reason: 'inconsistent', limit: inconsistent };
  return { ok: true, limits: Object.freeze({ ...limits }) };
}

function firstInconsistency(l: AdmissionLimits): keyof AdmissionLimits | undefined {
  if (l.calculationPerTenant > l.calculationGlobal) return 'calculationPerTenant';
  if (l.editPauseBatches > l.editBatchesPerSession) return 'editPauseBatches';
  if (l.editPauseBytes > l.editBytesPerSession) return 'editPauseBytes';
  if (l.workerSoftMemoryBytes >= l.workerHardMemoryBytes) return 'workerSoftMemoryBytes';
  if (l.calibrationReserveBytes + l.editReserveBytes >= l.workerSoftMemoryBytes) {
    return 'editReserveBytes';
  }
  if (l.pinHoldsPerWorker < l.pinsPerWorker) return 'pinHoldsPerWorker';
  // A session's live requests must fit its identity ledger: queued edits plus two runs.
  if (l.requestLinks < l.editBatchesPerSession + 2 * l.contributorsPerJob) return 'requestLinks';
  if (l.contributorsPerJob > l.calculationPerTenant) return 'contributorsPerJob';
  if (l.ledgersPerTenant > l.workbookLedgers) return 'ledgersPerTenant';
  return undefined;
}
