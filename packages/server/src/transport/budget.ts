/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * The shared in-flight budget of the transport (design section 6: "Cap total in-flight bytes
 * across sessions at 16 MiB"). A connection reserves its fixed worst-case share before it
 * exists. It charges each buffered byte inside that share before it allocates or keeps the
 * bytes, so the sum of live charges never exceeds the budget. Reservation is not waiting: an
 * unavailable share is refused at once.
 */
import { TRANSPORT_IN_FLIGHT_BYTES } from './limits';
import type { Result } from './types';

/** Exact counters of the budget. They never drive enforcement. */
export interface BudgetCounters {
  readonly limitBytes: number;
  readonly reservedBytes: number;
  readonly peakReservedBytes: number;
  readonly chargedBytes: number;
  readonly peakChargedBytes: number;
  readonly reservations: number;
  readonly releases: number;
  readonly refusals: number;
}

/** One reserved share. `release` is single use. */
export interface BudgetReservation {
  readonly bytes: number;
  /** Charges bytes inside the share. Returns false, and charges nothing, above the share. */
  charge(bytes: number): boolean;
  /** Returns charged bytes. Returns false, and changes nothing, below zero. */
  discharge(bytes: number): boolean;
  readonly charged: number;
  /** Returns the share and any charge. Returns true only on the first call. */
  release(): boolean;
}

export class InFlightBudget {
  private reserved = 0;
  private peakReserved = 0;
  private charged = 0;
  private peakCharged = 0;
  private reservationCount = 0;
  private releaseCount = 0;
  private refusalCount = 0;

  constructor(readonly limitBytes: number = TRANSPORT_IN_FLIGHT_BYTES) {
    if (
      !Number.isSafeInteger(limitBytes) ||
      limitBytes <= 0 ||
      limitBytes > TRANSPORT_IN_FLIGHT_BYTES
    ) {
      throw new RangeError('The in-flight budget must be a positive integer within the profile.');
    }
  }

  reserve(bytes: number): Result<BudgetReservation, 'invalid-size' | 'budget-exhausted'> {
    if (!Number.isSafeInteger(bytes) || bytes <= 0) return { ok: false, reason: 'invalid-size' };
    if (bytes > this.limitBytes - this.reserved) {
      this.refusalCount += 1;
      return { ok: false, reason: 'budget-exhausted' };
    }
    this.reserved += bytes;
    this.peakReserved = Math.max(this.peakReserved, this.reserved);
    this.reservationCount += 1;
    return { ok: true, value: this.share(bytes) };
  }

  counters(): BudgetCounters {
    return {
      limitBytes: this.limitBytes,
      reservedBytes: this.reserved,
      peakReservedBytes: this.peakReserved,
      chargedBytes: this.charged,
      peakChargedBytes: this.peakCharged,
      reservations: this.reservationCount,
      releases: this.releaseCount,
      refusals: this.refusalCount,
    };
  }

  private share(bytes: number): BudgetReservation {
    let live = true;
    let charged = 0;
    const charge = (amount: number): boolean => {
      if (!live || !Number.isSafeInteger(amount) || amount < 0 || amount > bytes - charged)
        return false;
      charged += amount;
      this.charged += amount;
      this.peakCharged = Math.max(this.peakCharged, this.charged);
      return true;
    };
    const discharge = (amount: number): boolean => {
      if (!live || !Number.isSafeInteger(amount) || amount < 0 || amount > charged) return false;
      charged -= amount;
      this.charged -= amount;
      return true;
    };
    const release = (): boolean => {
      if (!live) return false;
      live = false;
      this.charged -= charged;
      charged = 0;
      this.reserved -= bytes;
      this.releaseCount += 1;
      return true;
    };
    return {
      bytes,
      charge,
      discharge,
      get charged() {
        return charged;
      },
      release,
    };
  }
}
