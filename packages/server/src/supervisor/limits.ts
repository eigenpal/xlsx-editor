/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Supervisor limits (design section 6, "Resource limits and failure containment"). The
 * supervisor resolves the admission, residency and transport limits together and refuses a
 * combination that the owners cannot hold at the same time. Only trusted configuration can
 * lower a value. No request and no workbook setting can change one. Every value is proposed
 * and unmeasured. Units: bytes, CPU microseconds, monotonic milliseconds.
 */
import { type AdmissionLimits, resolveAdmissionLimits } from '../admission/limits';
import { type ResidencyProfile, resolveResidencyProfile } from '../residency/limits';
import {
  type TransportLimits,
  type TransportLimitsInput,
  resolveTransportLimits,
} from '../transport/limits';
import { type ComposeFault, type Result, isPositiveId } from './codes';
import { REQUEST_METADATA_BYTES } from './metadata';

const MIB = 1024 * 1024;

export interface SupervisorOwnLimits {
  /**
   * The period of the supervisor timer: deadlines, samples and progress. Proposal: 50 ms. At
   * most the transport cancel acknowledgement and half the admission memory sample age.
   */
  readonly tickMs: number;
  /** The period of the residency sweep. Proposal: 1 s. At most a tenth of each idle period. */
  readonly sweepMs: number;
  /**
   * The resident memory reservation of one session: parsed store, recovery and serialization.
   * Proposal: 64 MiB until the writer reports a measured estimate.
   */
  readonly residentReserveBytes: number;
  /** Fixed memory over the body of an echo job. Proposal: 1 MiB. */
  readonly echoOverheadBytes: number;
  /** The memory estimate of a compute job. Proposal: 32 MiB. */
  readonly computeBytes: number;
  /** CPU of one maintenance operation (checkpoint, restore). Proposal: 10 CPU seconds. */
  readonly maintenanceCpuMicros: number;
  /** Elapsed time of one maintenance operation. Proposal: 20 s. */
  readonly maintenanceElapsedMs: number;
  /** Starts that wait for the one operation slot of a worker. Proposal: four. */
  readonly waitingStarts: number;
  /** The payload mode of the capsule, 0 to 15. Trusted configuration only. */
  readonly capsuleMode: number;
  /**
   * The longest wait after the release for the first outside memory reading. Without one the
   * launch fails. Proposal: 1 s, twenty executor sample intervals.
   */
  readonly firstSampleMs: number;
}

export const SUPERVISOR_PROFILE: SupervisorOwnLimits = Object.freeze({
  tickMs: 50,
  sweepMs: 1_000,
  residentReserveBytes: 64 * MIB,
  echoOverheadBytes: 1 * MIB,
  computeBytes: 32 * MIB,
  maintenanceCpuMicros: 10_000_000,
  maintenanceElapsedMs: 20_000,
  waitingStarts: 4,
  capsuleMode: 0,
  firstSampleMs: 1_000,
});

/** Values where a larger number is not looser. */
const FREE: ReadonlySet<keyof SupervisorOwnLimits> = new Set(['capsuleMode']);
/** Values where a larger number is stricter. They can only rise. */
const RISE_ONLY: ReadonlySet<keyof SupervisorOwnLimits> = new Set(['tickMs', 'sweepMs']);

export interface SupervisorLimitsInput {
  readonly admission?: Readonly<Partial<Record<keyof AdmissionLimits, number>>>;
  readonly residency?: Readonly<Partial<Record<keyof ResidencyProfile, number>>>;
  readonly transport?: TransportLimitsInput;
  readonly supervisor?: Readonly<Partial<Record<keyof SupervisorOwnLimits, number>>>;
  /** Host-measured storage. The profile uses the lower of configured and available. */
  readonly availableStorageBytes?: number;
}

export interface SupervisorLimits {
  readonly admission: AdmissionLimits;
  readonly residency: ResidencyProfile;
  readonly transport: TransportLimits;
  readonly own: SupervisorOwnLimits;
}

function resolveOwn(
  lower: Readonly<Partial<Record<string, number>>>
): SupervisorOwnLimits | undefined {
  const out: Record<string, number> = Object.create(null);
  for (const key of Object.keys(SUPERVISOR_PROFILE) as (keyof SupervisorOwnLimits)[]) {
    out[key] = SUPERVISOR_PROFILE[key];
  }
  for (const key of Object.keys(lower)) {
    if (!Object.hasOwn(SUPERVISOR_PROFILE, key)) return undefined;
    const name = key as keyof SupervisorOwnLimits;
    const value = lower[name];
    if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) return undefined;
    const base = SUPERVISOR_PROFILE[name];
    if (FREE.has(name)) {
      if (value > 15) return undefined;
    } else if (value === 0 || (RISE_ONLY.has(name) ? value < base : value > base)) {
      return undefined;
    }
    out[name] = value;
  }
  return Object.freeze(out as unknown as SupervisorOwnLimits);
}

/**
 * Resolves the limits of every owner and checks that they agree. Refuses instead of clamping.
 * Tests lower the profile to tiny values. Nothing here can raise a value.
 */
export function resolveSupervisorLimits(
  input: SupervisorLimitsInput = {}
): Result<SupervisorLimits, ComposeFault> {
  const admission = resolveAdmissionLimits(input.admission ?? {});
  if (!admission.ok) return { ok: false, reason: 'admission-limits' };
  const residency = resolveResidencyProfile(
    input.residency ?? {},
    input.availableStorageBytes === undefined ? {} : { storageBytes: input.availableStorageBytes }
  );
  if (!residency.ok) return { ok: false, reason: 'residency-profile' };
  const transport = resolveTransportLimits(input.transport ?? {});
  if (!transport.ok) return { ok: false, reason: 'transport-limits' };
  const own = resolveOwn(input.supervisor ?? {});
  if (own === undefined) return { ok: false, reason: 'options-invalid' };
  const a = admission.limits;
  const r = residency.profile;
  const t = transport.value;
  const consistent =
    // Every admitted worker needs a residency slot, and no more workers than slots run.
    a.workers === r.workerSlots &&
    // A worker serves one session: admission lanes cover active and idle sessions only.
    a.sessionLanes <= r.activeSessions + r.idleSessions &&
    // Work leases cover queued edits and one running and one pending calculation.
    r.maxPendingWork >= a.editBatchesPerSession + 2 &&
    // Pinned layers agree.
    r.maxPinnedRevisions >= a.pinsPerWorker &&
    // The transport acknowledges a cancellation within the admission deadline.
    t.cancelAckMs <= a.cancelAckMs &&
    // The command metadata fits both bounds.
    t.maxMetadataBytes >= REQUEST_METADATA_BYTES &&
    a.metadataBytes >= REQUEST_METADATA_BYTES &&
    // An echo body fits one edit batch and the edit channel.
    t.channels.edit.maxBodyBytes <= a.editBytesPerSession &&
    // A checkpoint fits the job channel.
    r.idleStorageBytes <= t.channels.job.maxBodyBytes &&
    // A resident reservation leaves room for work under the soft limit.
    own.residentReserveBytes < a.workerSoftMemoryBytes &&
    own.maintenanceElapsedMs <= a.jobElapsedMs &&
    own.maintenanceCpuMicros <= a.jobCpuMicros &&
    isPositiveId(own.waitingStarts) &&
    // The timer applies cancel deadlines and refreshes memory samples. A slower timer would let
    // an acknowledgement deadline pass unseen, or a sample age out between two readings.
    own.tickMs <= t.cancelAckMs &&
    own.tickMs * 2 <= a.memorySampleMaxAgeMs &&
    own.tickMs <= own.firstSampleMs &&
    // The sweep runs at least ten times within each idle period that it enforces.
    own.sweepMs >= own.tickMs &&
    own.sweepMs * 10 <= r.idleWorkerTimeoutMs &&
    own.sweepMs * 10 <= r.idleRetentionMs;
  if (!consistent) return { ok: false, reason: 'limits-inconsistent' };
  return { ok: true, value: Object.freeze({ admission: a, residency: r, transport: t, own }) };
}
