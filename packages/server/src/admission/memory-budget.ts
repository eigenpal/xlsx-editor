/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Memory reservations for one worker (design section 6: "Reserve memory before admission,
 * including resident sessions, staging, serialization and recovery", "Refuse new work at 768 MiB
 * estimated or sampled usage" and "Use the lower of configured and available resources").
 *
 * The soft limit is the lower of the configured soft limit and the same fraction of the hard limit
 * that isolation proved. A worker proven at 64 MiB therefore refuses at 48 MiB, not at 768 MiB.
 *
 * A sample shows memory that is in use now. It does not show work that is reserved but has not
 * allocated yet. So the projection is the larger of the samples and the confirmed resident
 * reservations, plus every unconfirmed resident reservation and every job reservation, plus the
 * request, plus the calibration reserve. A resident reservation is unconfirmed until the parent
 * reports with `confirmResident` that the session is loaded, and again after each change. The sum
 * does not depend on the order of the reservations. Running work can count twice, in the sample
 * and in its reservation. That error is on the safe side. A calculation also
 * leaves the part of the edit reserve that edit reservations do not already use. The heap sample can only raise the estimate. The hard limit itself
 * belongs to isolation, not to this class.
 */
import { checkedAdd, isCount } from './codes';
import type { AdmissionLimits } from './limits';

export interface MemorySample {
  /** Process-group usage read from outside the worker, in bytes. */
  readonly measuredBytes: number;
  /**
   * Heap usage that the worker reported, in bytes, when the worker reported one. An absent heap
   * value stays absent: it is never stored or reported as zero. The outside reading is required.
   */
  readonly heapBytes?: number | undefined;
}

export type MemoryUse = 'calculation' | 'edit' | 'resident';

export type MemoryResult =
  | { readonly ok: true }
  | {
      readonly ok: false;
      readonly reason: 'memory-soft-limit' | 'memory-unmeasured' | 'arithmetic' | 'session-lanes';
    };

export interface MemoryView {
  readonly softLimitBytes: number;
  readonly reservedBytes: number;
  readonly jobBytes: number;
  readonly residentBytes: number;
  readonly measuredBytes: number | undefined;
  readonly heapBytes: number | undefined;
  readonly sampleAgeMs: number | undefined;
}

export class WorkerMemory {
  readonly #limits: AdmissionLimits;
  readonly #soft: number;
  readonly #jobs = new Map<number, { bytes: number; edit: boolean }>();
  readonly #resident = new Map<number, { bytes: number; allocated: boolean }>();
  #jobBytes = 0;
  #editJobBytes = 0;
  #residentBytes = 0;
  #allocatedResidentBytes = 0;
  #sample: MemorySample | undefined;
  #sampleAtMs = 0;

  /** `provenHardBytes` is the hard limit that isolation read, or `undefined` without isolation. */
  constructor(limits: AdmissionLimits, provenHardBytes: number | undefined) {
    this.#limits = limits;
    const scaled =
      provenHardBytes === undefined
        ? limits.workerSoftMemoryBytes
        : Math.floor(
            provenHardBytes * (limits.workerSoftMemoryBytes / limits.workerHardMemoryBytes)
          );
    this.#soft = Math.min(limits.workerSoftMemoryBytes, scaled);
  }

  get softLimitBytes(): number {
    return this.#soft;
  }

  get reservedBytes(): number {
    return this.#jobBytes + this.#residentBytes;
  }

  /** Records a sample. A malformed sample is ignored and reported false. */
  observe(sample: MemorySample, nowMs: number): boolean {
    const heap = sample.heapBytes;
    if (!isCount(sample.measuredBytes) || (heap !== undefined && !isCount(heap))) return false;
    this.#sample = { measuredBytes: sample.measuredBytes, heapBytes: heap };
    this.#sampleAtMs = nowMs;
    return true;
  }

  /** Checks whether `bytes` more fit, without reserving. */
  fits(bytes: number, use: MemoryUse, needFreshSample: boolean, nowMs: number): MemoryResult {
    const sample = this.#sample;
    if (needFreshSample) {
      if (sample === undefined || nowMs - this.#sampleAtMs > this.#limits.memorySampleMaxAgeMs) {
        return { ok: false, reason: 'memory-unmeasured' };
      }
    }
    const observed = Math.max(
      this.#allocatedResidentBytes,
      sample?.measuredBytes ?? 0,
      // An absent heap value adds nothing to the estimate. It is not a measured zero.
      sample?.heapBytes ?? 0
    );
    const unallocated = this.#residentBytes - this.#allocatedResidentBytes;
    const editReserve = Math.max(0, this.#limits.editReserveBytes - this.#editJobBytes);
    const headroom = this.#limits.calibrationReserveBytes + (use === 'edit' ? 0 : editReserve);
    let projected: number | undefined = observed;
    for (const add of [unallocated, this.#jobBytes, bytes, headroom]) {
      projected = projected === undefined ? undefined : checkedAdd(projected, add);
    }
    if (projected === undefined) return { ok: false, reason: 'arithmetic' };
    if (projected > this.#soft) return { ok: false, reason: 'memory-soft-limit' };
    return { ok: true };
  }

  /** Reserves memory for a job. A job holds one reservation. */
  reserveJob(
    job: number,
    bytes: number,
    use: MemoryUse,
    fresh: boolean,
    nowMs: number
  ): MemoryResult {
    const fit = this.fits(bytes, use, fresh, nowMs);
    if (!fit.ok) return fit;
    this.#jobs.set(job, { bytes, edit: use === 'edit' });
    this.#jobBytes += bytes;
    if (use === 'edit') this.#editJobBytes += bytes;
    return fit;
  }

  /**
   * Grows a job reservation to `bytes` when that fits. The check runs even when the reservation
   * does not grow, so a stale sample or a worker over its soft limit refuses the added request.
   */
  growJob(job: number, bytes: number, use: MemoryUse, fresh: boolean, nowMs: number): MemoryResult {
    const held = this.#jobs.get(job);
    const grow = Math.max(0, bytes - (held?.bytes ?? 0));
    const fit = this.fits(grow, use, fresh, nowMs);
    if (!fit.ok) return fit;
    const edit = held?.edit ?? use === 'edit';
    this.#jobs.set(job, { bytes: (held?.bytes ?? 0) + grow, edit });
    this.#jobBytes += grow;
    if (edit) this.#editJobBytes += grow;
    return fit;
  }

  /** The reservation of one job, in bytes. */
  jobBytesOf(job: number): number {
    return this.#jobs.get(job)?.bytes ?? 0;
  }

  releaseJob(job: number): number {
    const held = this.#jobs.get(job);
    if (held === undefined) return 0;
    this.#jobs.delete(job);
    this.#jobBytes -= held.bytes;
    if (held.edit) this.#editJobBytes -= held.bytes;
    return held.bytes;
  }

  /** The resident reservation of one session, in bytes. */
  residentOf(session: number): number {
    return this.#resident.get(session)?.bytes ?? 0;
  }

  /**
   * Sets the resident reservation of one session: its parsed store, recovery and serialization
   * space. The parent supplies the estimate. Growth must fit, and a new session must fit the
   * resident session limit. A reduction always succeeds. Any change makes the reservation
   * unconfirmed again.
   */
  setResident(session: number, bytes: number, fresh: boolean, nowMs: number): MemoryResult {
    const held = this.#resident.get(session);
    const heldBytes = held?.bytes ?? 0;
    if (bytes > heldBytes) {
      if (held === undefined && this.#resident.size >= this.#limits.residentSessionsPerWorker) {
        return { ok: false, reason: 'session-lanes' };
      }
      // A confirmed reservation that changes counts as unallocated in full.
      const added = held?.allocated === true ? bytes : bytes - heldBytes;
      const fit = this.fits(added, 'resident', fresh, nowMs);
      if (!fit.ok) return fit;
    }
    if (held?.allocated === true) this.#allocatedResidentBytes -= heldBytes;
    if (bytes === 0) this.#resident.delete(session);
    else this.#resident.set(session, { bytes, allocated: false });
    this.#residentBytes += bytes - heldBytes;
    return { ok: true };
  }

  /** Records that a session's resident memory is now allocated, so the sample includes it. */
  confirmResident(session: number): boolean {
    const held = this.#resident.get(session);
    if (held === undefined) return false;
    if (!held.allocated) {
      held.allocated = true;
      this.#allocatedResidentBytes += held.bytes;
    }
    return true;
  }

  /** Releases every reservation, for example after the worker exits and its group is reclaimed. */
  releaseAll(): number {
    const released = this.reservedBytes;
    this.#jobs.clear();
    this.#resident.clear();
    this.#jobBytes = 0;
    this.#editJobBytes = 0;
    this.#residentBytes = 0;
    this.#allocatedResidentBytes = 0;
    this.#sample = undefined;
    return released;
  }

  view(nowMs: number): MemoryView {
    return {
      softLimitBytes: this.#soft,
      reservedBytes: this.reservedBytes,
      jobBytes: this.#jobBytes,
      residentBytes: this.#residentBytes,
      measuredBytes: this.#sample?.measuredBytes,
      heapBytes: this.#sample?.heapBytes,
      sampleAgeMs: this.#sample === undefined ? undefined : nowMs - this.#sampleAtMs,
    };
  }
}
