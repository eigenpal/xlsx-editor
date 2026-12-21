/*
Copyright (c) 2026 Eigenpal, Inc. All rights reserved.
Licensed under the EigenPal Pro Evaluation License 1.0. See LICENSE.md in this package.
Production use requires a commercial agreement: licensing@eigenpal.com
*/
/**
 * Weighted rotation of tenants (design section 6: "Schedule tenants in weighted rotation"). Each
 * pick adds every eligible tenant's weight to its credit, chooses the highest credit and charges it
 * the eligible total. Over any run where the same tenants stay eligible, each tenant gets picks in
 * proportion to its weight, and no tenant waits more than one full round. Ties go to the earlier
 * entry in the caller's order, so a run is deterministic.
 *
 * Credit is kept only for tenants that the caller has not forgotten. The controller forgets a
 * tenant when it has no queued work, so the state is bounded by the queue bounds.
 */
export interface RotationEntry {
  readonly tenant: number;
  readonly weight: number;
}

/** Credit stays within this bound, so a tenant that is eligible but blocked cannot hoard picks. */
const CREDIT_BOUND = 1 << 20;

export class WeightedRotation {
  readonly #credit = new Map<number, number>();

  pick(eligible: readonly RotationEntry[]): number | undefined {
    if (eligible.length === 0) return undefined;
    let total = 0;
    let best: RotationEntry | undefined;
    let bestCredit = -Infinity;
    for (const entry of eligible) {
      total += entry.weight;
      const credit = Math.min(CREDIT_BOUND, (this.#credit.get(entry.tenant) ?? 0) + entry.weight);
      this.#credit.set(entry.tenant, credit);
      if (credit > bestCredit) {
        best = entry;
        bestCredit = credit;
      }
    }
    if (best === undefined) return undefined;
    this.#credit.set(best.tenant, Math.max(-CREDIT_BOUND, bestCredit - total));
    return best.tenant;
  }

  forget(tenant: number): void {
    this.#credit.delete(tenant);
  }

  get size(): number {
    return this.#credit.size;
  }
}
